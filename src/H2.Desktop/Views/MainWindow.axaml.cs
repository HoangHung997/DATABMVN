using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading.Tasks;
using Avalonia;
using Avalonia.Controls;
using Avalonia.Controls.Primitives;
using Avalonia.Controls.Templates;
using Avalonia.Data;
using Avalonia.Input;
using Avalonia.Interactivity;
using Avalonia.Layout;
using Avalonia.Media;
using Avalonia.Platform.Storage;
using Avalonia.Threading;
using Avalonia.VisualTree;
using H2.AppServices;
using H2.Core;
using H2.Desktop.Services;
using H2.Desktop.ViewModels;

namespace H2.Desktop.Views;

public partial class MainWindow : Window
{
    private MainViewModel? _attachedViewModel;
    private int _previousTabIndex;
    private bool _syncingWordSelection;
    private readonly DispatcherTimer _fieldSelectionTimer;
    private SpreadsheetRowViewModel? _contextInsertRow;
    private int _contextInsertColumnIndex = -1;
    private double _mainZoomPercent = 100;
    private SpreadsheetCellViewModel? _mainSelectedCell;
    private readonly Dictionary<string, MainGridViewState> _mainGridStates =
        new(StringComparer.OrdinalIgnoreCase);
    private SpreadsheetRowViewModel? _resizingRow;
    private Control? _rowResizeHandle;
    private Point _rowResizeStart;
    private double _rowResizeStartHeight;
    private bool _closeApproved;
    private bool _closePromptOpen;

    private readonly record struct MainGridViewState(
        int RowNumber,
        int ColumnDisplayIndex,
        Vector Offset,
        double ZoomPercent);

    private enum SavePromptChoice
    {
        Cancel,
        Save,
        Discard
    }

    public MainWindow()
    {
        InitializeComponent();
        AddHandler(
            InputElement.KeyDownEvent,
            MainWindow_KeyDown,
            RoutingStrategies.Tunnel,
            handledEventsToo: true);
        DataContextChanged += MainWindow_DataContextChanged;
        MainTabs.SelectionChanged += MainTabs_SelectionChanged;
        MainGrid.AddHandler(
            PointerWheelChangedEvent,
            MainGrid_PointerWheelChanged,
            RoutingStrategies.Tunnel,
            handledEventsToo: true);
        _fieldSelectionTimer = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(1600) };
        _fieldSelectionTimer.Tick += FieldSelectionTimer_Tick;
        Closing += MainWindow_Closing;
        Closed += (_, _) =>
        {
            RemoveHandler(InputElement.KeyDownEvent, MainWindow_KeyDown);
            _fieldSelectionTimer.Stop();
            DocumentShell.Dispose();
            (DataContext as MainViewModel)?.CloseInMemoryWorkbook();
        };
        _previousTabIndex = MainTabs.SelectedIndex;
        AttachViewModel();
    }

    private async void BrowseWorkbook_Click(object? sender, RoutedEventArgs e)
        => await BrowseWorkbookAsync();

    private async void BrowseWord_Click(object? sender, RoutedEventArgs e)
        => await BrowseWordAsync();

    private async void BrowseOutput_Click(object? sender, RoutedEventArgs e)
        => await BrowseOutputAsync();

    private async void UpdateVerNew_Click(object? sender, RoutedEventArgs e)
    {
        if (DataContext is not MainViewModel viewModel)
            return;

        var dialog = new FieldMappingDialog(
            new FieldMappingStore(),
            viewModel.BuildInitialFieldMappings());
        FieldMappingDialogResult? result = await dialog.ShowDialog<FieldMappingDialogResult?>(this);
        if (result != null)
            viewModel.UpdateVerNew(result.Mappings);
    }

    private void SheetButton_Click(object? sender, RoutedEventArgs e)
    {
        if (DataContext is MainViewModel viewModel && sender is Button { Tag: string sheetName })
        {
            CaptureMainGridState(viewModel);
            viewModel.SelectSheet(sheetName);
            RestoreMainGridState(viewModel);
        }
    }

    private void DocumentFilter_TextChanged(object? sender, TextChangedEventArgs e)
    {
        if (sender is TextBox textBox && DataContext is MainViewModel viewModel)
            viewModel.SetDocumentRowFilter(textBox.Text);
    }

    private void DocumentRibbonToggle_Click(object? sender, RoutedEventArgs e)
    {
        if (DocumentShell.Ribbon is not { } ribbon)
            return;

        ribbon.IsMinimized = !ribbon.IsMinimized;
        DocumentRibbonToggleIcon.RenderTransform = new RotateTransform(
            ribbon.IsMinimized ? 0 : 180);
        ToolTip.SetTip(
            DocumentRibbonToggleButton,
            ribbon.IsMinimized ? "Mo rong Trang dau" : "Thu gon Trang dau");
    }

    private void DocumentShell_ActiveWorksheetChanged(object? sender, EventArgs e)
    {
        if (DataContext is MainViewModel viewModel)
            viewModel.SetDocumentEditorActiveSheet(DocumentShell.ActiveWorksheetName);
    }

    private void DocumentShell_InteractionFailed(
        object? sender,
        NeraSpreadSheet.Avalonia.SpreadsheetInteractionFailedEventArgs e)
    {
        if (DataContext is MainViewModel viewModel)
            viewModel.StatusMessage = e.Exception.Message;
    }

    private async void MainWindow_KeyDown(object? sender, KeyEventArgs e)
    {
        bool ctrl = e.KeyModifiers.HasFlag(KeyModifiers.Control) ||
                    e.KeyModifiers.HasFlag(KeyModifiers.Meta);
        bool shift = e.KeyModifiers.HasFlag(KeyModifiers.Shift);

        if (ctrl && e.Key == Key.O)
        {
            e.Handled = true;
            await BrowseWorkbookAsync();
        }
        else if (ctrl && e.Key == Key.W)
        {
            e.Handled = true;
            await BrowseWordAsync();
        }
        else if (ctrl && shift && e.Key == Key.S)
        {
            e.Handled = true;
            await BrowseOutputAsync();
        }
        else if (ctrl && e.Key == Key.S && DataContext is MainViewModel saveVm)
        {
            e.Handled = true;
            await SaveWorkbookSessionAsync(
                saveVm,
                recalculate: false,
                documentSession: saveVm.SelectedTabIndex == 1);
        }
        else if (ctrl && e.Key == Key.Enter && DataContext is MainViewModel vm)
        {
            e.Handled = true;
            vm.UpdateDocumentCommand.Execute(null);
        }
        else if (ctrl && DataContext is MainViewModel insertVm && insertVm.SelectedTabIndex == 0)
        {
            string? format = e.Key switch
            {
                Key.D1 => string.Empty,
                Key.D2 => MergeFieldFormat.Date,
                Key.D3 => MergeFieldFormat.Upper,
                Key.D4 => MergeFieldFormat.Day,
                Key.D5 => "MM",
                Key.D6 => MergeFieldFormat.Year,
                _ => null
            };

            if (format != null)
            {
                e.Handled = true;
                insertVm.InsertMergeFieldFromCell(
                    MainGrid.SelectedItem as SpreadsheetRowViewModel,
                    GetCurrentSpreadsheetColumnIndex(),
                    format);
            }
        }
    }

    private async Task<bool> SaveWorkbookSessionAsync(
        MainViewModel viewModel,
        bool recalculate,
        bool documentSession)
    {
        if (documentSession && !DocumentShell.CommitEditor())
            return false;
        if (!await viewModel.SaveWorkbookAsync())
            return false;

        if (recalculate)
            await viewModel.RecalculateWorkbookAsync();
        return true;
    }

    private async void MainWindow_Closing(object? sender, WindowClosingEventArgs e)
    {
        if (_closeApproved)
            return;

        if (_closePromptOpen)
        {
            e.Cancel = true;
            return;
        }

        if (DataContext is not MainViewModel viewModel ||
            (!viewModel.IsWorkbookDirty && !viewModel.HasUnsavedSourceChanges))
        {
            return;
        }

        e.Cancel = true;
        _closePromptOpen = true;
        try
        {
            SavePromptChoice choice = await ShowUnsavedChangesDialogAsync();
            if (choice == SavePromptChoice.Cancel)
                return;

            if (choice == SavePromptChoice.Save)
            {
                bool saved = await SaveWorkbookSessionAsync(
                    viewModel,
                    recalculate: false,
                    documentSession: viewModel.SelectedTabIndex == 1);
                if (!saved || viewModel.IsWorkbookDirty || viewModel.HasUnsavedSourceChanges)
                    return;
            }

            _closeApproved = true;
            Close();
        }
        finally
        {
            _closePromptOpen = false;
        }
    }

    private async Task<SavePromptChoice> ShowUnsavedChangesDialogAsync()
    {
        var saveButton = new Button { Content = "Luu", MinWidth = 76 };
        var discardButton = new Button { Content = "Khong luu", MinWidth = 90 };
        var cancelButton = new Button { Content = "Huy", MinWidth = 76 };
        var dialog = new Window
        {
            Title = "DLDA",
            Width = 410,
            Height = 170,
            CanResize = false,
            WindowStartupLocation = WindowStartupLocation.CenterOwner,
            Content = new Border
            {
                Padding = new Thickness(18),
                Child = new StackPanel
                {
                    Spacing = 18,
                    Children =
                    {
                        new TextBlock
                        {
                            Text = "File DLDA co thay doi chua duoc luu.",
                            TextWrapping = TextWrapping.Wrap,
                            FontSize = 14
                        },
                        new StackPanel
                        {
                            Orientation = Orientation.Horizontal,
                            HorizontalAlignment = HorizontalAlignment.Right,
                            Spacing = 8,
                            Children = { saveButton, discardButton, cancelButton }
                        }
                    }
                }
            }
        };
        saveButton.Click += (_, _) => dialog.Close(SavePromptChoice.Save);
        discardButton.Click += (_, _) => dialog.Close(SavePromptChoice.Discard);
        cancelButton.Click += (_, _) => dialog.Close(SavePromptChoice.Cancel);
        return await dialog.ShowDialog<SavePromptChoice>(this);
    }

    private async Task BrowseWorkbookAsync()
    {
        IReadOnlyList<IStorageFile> files = await StorageProvider.OpenFilePickerAsync(new FilePickerOpenOptions
        {
            Title = "Open data workbook",
            AllowMultiple = false,
            FileTypeFilter =
            [
                new FilePickerFileType("Data workbook")
                {
                    Patterns = ["*.dlda", "*.xlsx"]
                }
            ]
        });

        if (files.Count > 0 && DataContext is MainViewModel vm)
            vm.LoadWorkbook(files[0].Path.LocalPath);
    }

    private async Task BrowseWordAsync()
    {
        IReadOnlyList<IStorageFolder> folders = await StorageProvider.OpenFolderPickerAsync(new FolderPickerOpenOptions
        {
            Title = "Choose folder containing Word documents",
            AllowMultiple = false
        });

        if (folders.Count > 0 && DataContext is MainViewModel vm)
            vm.LoadWordFolder(folders[0].Path.LocalPath);
    }

    private async Task BrowseOutputAsync()
    {
        IStorageFile? file = await StorageProvider.SaveFilePickerAsync(new FilePickerSaveOptions
        {
            Title = "Choose output document",
            SuggestedFileName = "updated.docx",
            FileTypeChoices =
            [
                new FilePickerFileType("Word document")
                {
                    Patterns = ["*.docx"]
                }
            ]
        });

        if (file != null && DataContext is MainViewModel vm)
            vm.SetOutputPath(file.Path.LocalPath);
    }

    private void MainWindow_DataContextChanged(object? sender, EventArgs e)
        => AttachViewModel();

    private void AttachViewModel()
    {
        if (_attachedViewModel != null)
        {
            _attachedViewModel.SheetGridChanged -= ViewModel_SheetGridChanged;
            _attachedViewModel.DocumentSpreadsheetSessionChanged -= ViewModel_DocumentSpreadsheetSessionChanged;
        }

        _attachedViewModel = DataContext as MainViewModel;
        if (_attachedViewModel == null)
            return;

        _attachedViewModel.SheetGridChanged += ViewModel_SheetGridChanged;
        _attachedViewModel.DocumentSpreadsheetSessionChanged += ViewModel_DocumentSpreadsheetSessionChanged;
        AttachDocumentSpreadsheetSession(_attachedViewModel);
        RebuildSheetGridColumns(_attachedViewModel);
    }

    private void ViewModel_DocumentSpreadsheetSessionChanged(object? sender, EventArgs e)
    {
        if (sender is MainViewModel viewModel)
            AttachDocumentSpreadsheetSession(viewModel);
    }

    private void AttachDocumentSpreadsheetSession(MainViewModel viewModel)
    {
        if (ReferenceEquals(DocumentShell.Session, viewModel.DocumentSpreadsheetSession))
            return;

        DocumentShell.Session = viewModel.DocumentSpreadsheetSession;
        DocumentShell.ActivateWorksheet(viewModel.PreferredDocumentSheet);
    }

    private async void DocumentShell_SaveRequested(object? sender, EventArgs e)
    {
        if (DataContext is MainViewModel viewModel)
        {
            await SaveWorkbookSessionAsync(
                viewModel,
                recalculate: false,
                documentSession: true);
        }
    }

    private void ViewModel_SheetGridChanged(object? sender, EventArgs e)
    {
        if (sender is not MainViewModel viewModel)
            return;

        int activeTab = MainTabs.SelectedIndex;
        if (activeTab == 0)
            RebuildGridColumns(MainGrid, viewModel, isReadOnly: true);
    }

    private void RebuildSheetGridColumns(MainViewModel viewModel)
    {
        int activeTab = MainTabs.SelectedIndex;
        if (activeTab == 0)
            RebuildGridColumns(MainGrid, viewModel, isReadOnly: true);
        else if (activeTab == 1)
            ConfigureDocumentShell(viewModel);
    }

    private void ConfigureDocumentShell(MainViewModel viewModel)
    {
        AttachDocumentSpreadsheetSession(viewModel);
        DocumentShell.ActivateWorksheet(viewModel.PreferredDocumentSheet);
    }

    private void RebuildGridColumns(DataGrid grid, MainViewModel viewModel, bool isReadOnly)
    {
        grid.Columns.Clear();
        grid.Columns.Add(new DataGridTemplateColumn
        {
            Header = "#",
            IsReadOnly = true,
            Width = new DataGridLength(36),
            CellTemplate = CreateRowNumberTemplate()
        });

        for (int i = 0; i < viewModel.SheetColumnHeaders.Count; i++)
        {
            double width = viewModel.GetActiveColumnWidth(i) is > 0
                ? viewModel.GetActiveColumnWidth(i)!.Value
                : i == 0 ? 160 : 200;
            grid.Columns.Add(new DataGridTemplateColumn
            {
                Header = viewModel.SheetColumnHeaders[i],
                IsReadOnly = isReadOnly,
                Width = new DataGridLength(width),
                MinWidth = 42,
                CellTemplate = CreateWorkbookCellTemplate(i),
                CellEditingTemplate = isReadOnly ? null : CreateWorkbookEditorTemplate(i)
            });
        }

        grid.InvalidateMeasure();
    }

    private IDataTemplate CreateRowNumberTemplate()
        => new FuncDataTemplate<SpreadsheetRowViewModel>((_, _) =>
        {
            var panel = new Grid();
            var text = new TextBlock
            {
                HorizontalAlignment = HorizontalAlignment.Center,
                VerticalAlignment = VerticalAlignment.Center,
                Margin = new Thickness(2)
            };
            text.Bind(TextBlock.TextProperty, new Binding(nameof(SpreadsheetRowViewModel.Number)));
            var resizeHandle = new Border
            {
                Height = 5,
                Background = Brushes.Transparent,
                VerticalAlignment = VerticalAlignment.Bottom,
                Cursor = new Cursor(StandardCursorType.SizeNorthSouth)
            };
            resizeHandle.PointerPressed += RowResizeHandle_PointerPressed;
            resizeHandle.PointerMoved += RowResizeHandle_PointerMoved;
            resizeHandle.PointerReleased += RowResizeHandle_PointerReleased;
            panel.Children.Add(text);
            panel.Children.Add(resizeHandle);
            return panel;
        });

    private static IDataTemplate CreateWorkbookCellTemplate(int columnIndex)
        => new FuncDataTemplate<SpreadsheetRowViewModel>((_, _) =>
        {
            string cellPath = $"Cells[{columnIndex}]";
            var border = new Border
            {
                Padding = new Thickness(4, 2)
            };
            border.Bind(Border.BackgroundProperty, new Binding($"{cellPath}.MainBackgroundColor"));
            border.Bind(Border.BorderBrushProperty, new Binding($"{cellPath}.MainBorderBrush"));
            border.Bind(Border.BorderThicknessProperty, new Binding($"{cellPath}.MainBorderThickness"));
            var text = new TextBlock
            {
                TextTrimming = TextTrimming.None,
                VerticalAlignment = VerticalAlignment.Center
            };
            text.Bind(TextBlock.TextProperty, new Binding($"{cellPath}.DisplayValue"));
            text.Bind(TextBlock.FontFamilyProperty, new Binding($"{cellPath}.FontFamilyName"));
            text.Bind(TextBlock.FontSizeProperty, new Binding($"{cellPath}.FontSizeValue"));
            text.Bind(TextBlock.ForegroundProperty, new Binding($"{cellPath}.ForegroundColor"));
            text.Bind(TextBlock.FontWeightProperty, new Binding($"{cellPath}.FontWeightValue"));
            text.Bind(TextBlock.FontStyleProperty, new Binding($"{cellPath}.FontStyleValue"));
            text.Bind(TextBlock.TextDecorationsProperty, new Binding($"{cellPath}.TextDecorationsValue"));
            text.Bind(TextBlock.TextAlignmentProperty, new Binding($"{cellPath}.TextAlignmentValue"));
            text.Bind(TextBlock.TextWrappingProperty, new Binding($"{cellPath}.TextWrappingValue"));
            border.Child = text;
            return border;
        });

    private static IDataTemplate CreateWorkbookEditorTemplate(int columnIndex)
        => new FuncDataTemplate<SpreadsheetRowViewModel>((_, _) =>
        {
            string cellPath = $"Cells[{columnIndex}]";
            var editor = new TextBox
            {
                AcceptsReturn = true,
                TextWrapping = TextWrapping.Wrap,
                VerticalContentAlignment = VerticalAlignment.Center,
                Padding = new Thickness(4, 2),
                BorderThickness = new Thickness(0)
            };
            editor.Bind(TextBox.TextProperty, new Binding($"{cellPath}.Input")
            {
                Mode = BindingMode.TwoWay
            });
            editor.Bind(TextBox.FontFamilyProperty, new Binding($"{cellPath}.FontFamilyName"));
            editor.Bind(TextBox.FontSizeProperty, new Binding($"{cellPath}.FontSizeValue"));
            editor.Bind(TextBox.ForegroundProperty, new Binding($"{cellPath}.ForegroundColor"));
            editor.Bind(TextBox.FontWeightProperty, new Binding($"{cellPath}.FontWeightValue"));
            editor.Bind(TextBox.FontStyleProperty, new Binding($"{cellPath}.FontStyleValue"));
            editor.Bind(TextBox.TextAlignmentProperty, new Binding($"{cellPath}.TextAlignmentValue"));
            return editor;
        });

    private void SpreadsheetGrid_LoadingRow(object? sender, DataGridRowEventArgs e)
    {
        e.Row.MinHeight = 22;
        e.Row.Bind(DataGridRow.HeightProperty, new Binding(nameof(SpreadsheetRowViewModel.Height))
        {
            Mode = BindingMode.TwoWay
        });
    }

    private void RowResizeHandle_PointerPressed(object? sender, PointerPressedEventArgs e)
    {
        if (sender is not Control handle ||
            handle.DataContext is not SpreadsheetRowViewModel row ||
            handle.GetVisualAncestors().OfType<DataGridRow>().FirstOrDefault() is not DataGridRow rowControl)
        {
            return;
        }

        _resizingRow = row;
        _rowResizeHandle = handle;
        _rowResizeStart = e.GetPosition(this);
        _rowResizeStartHeight = rowControl.Bounds.Height;
        e.Pointer.Capture(handle);
        e.Handled = true;
    }

    private void RowResizeHandle_PointerMoved(object? sender, PointerEventArgs e)
    {
        if (_resizingRow == null || !ReferenceEquals(sender, _rowResizeHandle))
            return;

        double delta = e.GetPosition(this).Y - _rowResizeStart.Y;
        _resizingRow.Height = Math.Max(22, _rowResizeStartHeight + delta);
        e.Handled = true;
    }

    private void RowResizeHandle_PointerReleased(object? sender, PointerReleasedEventArgs e)
    {
        if (_resizingRow == null || !ReferenceEquals(sender, _rowResizeHandle))
            return;

        e.Pointer.Capture(null);
        _resizingRow = null;
        _rowResizeHandle = null;
        e.Handled = true;
    }

    private void MainGrid_CellPointerPressed(object? sender, DataGridCellPointerPressedEventArgs e)
    {
        int columnIndex = e.Column.DisplayIndex - 1;
        SpreadsheetRowViewModel? row = e.Row.DataContext as SpreadsheetRowViewModel;
        PointerPoint point = e.PointerPressedEventArgs.GetCurrentPoint(MainGrid);

        if (row != null && columnIndex >= 0 &&
            (point.Properties.IsLeftButtonPressed || point.Properties.IsRightButtonPressed))
        {
            SelectMainGridCell(row, columnIndex, e.Column);
        }

        if (point.Properties.IsRightButtonPressed)
        {
            _contextInsertRow = columnIndex >= 0 ? row : null;
            _contextInsertColumnIndex = columnIndex;
            return;
        }

        if (!point.Properties.IsLeftButtonPressed || e.PointerPressedEventArgs.ClickCount < 2 ||
            columnIndex < 0 || DataContext is not MainViewModel viewModel)
        {
            return;
        }

        viewModel.InsertMergeFieldFromCell(row, columnIndex);
        e.PointerPressedEventArgs.Handled = true;
    }

    private void SelectMainGridCell(
        SpreadsheetRowViewModel row,
        int columnIndex,
        DataGridColumn column)
    {
        if (_mainSelectedCell != null)
            _mainSelectedCell.IsMainSelected = false;
        _mainSelectedCell = columnIndex < row.Cells.Count ? row.Cells[columnIndex] : null;
        if (_mainSelectedCell != null)
            _mainSelectedCell.IsMainSelected = true;
        MainGrid.SelectedItem = row;
        MainGrid.CurrentColumn = column;
    }

    private void CaptureMainGridState(MainViewModel viewModel)
    {
        if (string.IsNullOrWhiteSpace(viewModel.SelectedSheet))
            return;

        SpreadsheetRowViewModel? row = MainGrid.SelectedItem as SpreadsheetRowViewModel;
        int columnDisplayIndex = MainGrid.CurrentColumn?.DisplayIndex ?? -1;
        ScrollViewer? scrollViewer = MainGrid.GetVisualDescendants().OfType<ScrollViewer>().FirstOrDefault();
        _mainGridStates[viewModel.SelectedSheet] = new MainGridViewState(
            row?.Number ?? -1,
            columnDisplayIndex,
            scrollViewer?.Offset ?? default,
            _mainZoomPercent);
    }

    private void RestoreMainGridState(MainViewModel viewModel)
    {
        if (string.IsNullOrWhiteSpace(viewModel.SelectedSheet) ||
            !_mainGridStates.TryGetValue(viewModel.SelectedSheet, out MainGridViewState state))
        {
            return;
        }

        SetMainZoom(state.ZoomPercent);
        SpreadsheetRowViewModel? row = viewModel.SpreadsheetRows.FirstOrDefault(item =>
            item.Number == state.RowNumber);
        DataGridColumn? column = state.ColumnDisplayIndex >= 0 &&
                                 state.ColumnDisplayIndex < MainGrid.Columns.Count
            ? MainGrid.Columns[state.ColumnDisplayIndex]
            : null;
        if (row != null && column != null && state.ColumnDisplayIndex > 0)
            SelectMainGridCell(row, state.ColumnDisplayIndex - 1, column);

        Dispatcher.UIThread.Post(() =>
        {
            if (row != null && column != null)
                MainGrid.ScrollIntoView(row, column);
            Dispatcher.UIThread.Post(() =>
            {
                ScrollViewer? scrollViewer = MainGrid.GetVisualDescendants()
                    .OfType<ScrollViewer>()
                    .FirstOrDefault();
                if (scrollViewer != null)
                    scrollViewer.Offset = state.Offset;
            }, DispatcherPriority.Background);
        }, DispatcherPriority.Background);
    }

    private void InsertFormatMenuItem_Click(object? sender, RoutedEventArgs e)
    {
        if (DataContext is not MainViewModel viewModel ||
            sender is not MenuItem { Tag: string format } ||
            _contextInsertRow == null || _contextInsertColumnIndex < 0)
        {
            return;
        }

        viewModel.InsertMergeFieldFromCell(_contextInsertRow, _contextInsertColumnIndex, format);
    }

    private async void WordFieldsGrid_CellPointerPressed(object? sender, DataGridCellPointerPressedEventArgs e)
    {
        if (e.Column.DisplayIndex != 0 ||
            e.Row.DataContext is not WordFieldRowViewModel row ||
            DataContext is not MainViewModel viewModel)
        {
            return;
        }

        PointerPoint point = e.PointerPressedEventArgs.GetCurrentPoint(WordFieldsGrid);
        if (!point.Properties.IsLeftButtonPressed)
            return;

        WordFieldsGrid.SelectedItem = row;
        await viewModel.NavigateToWordFieldAsync(row);
        e.PointerPressedEventArgs.Handled = true;
    }

    private void SectionCombo_PointerWheelChanged(object? sender, PointerWheelEventArgs e)
    {
        if (DataContext is not MainViewModel viewModel || viewModel.WordSections.Count == 0)
            return;

        int current = viewModel.SelectedWordSection == null
            ? 0
            : viewModel.WordSections.IndexOf(viewModel.SelectedWordSection);
        int direction = e.Delta.Y < 0 ? 1 : -1;
        int next = Math.Clamp(current + direction, 0, viewModel.WordSections.Count - 1);
        if (next != current)
            viewModel.SelectedWordSection = viewModel.WordSections[next];
        e.Handled = true;
    }

    private async void SectionCombo_DropDownOpened(object? sender, EventArgs e)
    {
        if (DataContext is MainViewModel viewModel)
            await viewModel.RefreshWordSectionsAsync();
    }

    private void AutoHeightGrid_PointerReleased(object? sender, PointerReleasedEventArgs e)
    {
        if (sender is not DataGrid grid)
            return;

        Dispatcher.UIThread.Post(grid.InvalidateMeasure, DispatcherPriority.Background);
    }

    private void MainGrid_PointerWheelChanged(object? sender, PointerWheelEventArgs e)
    {
        if (!e.KeyModifiers.HasFlag(KeyModifiers.Control) &&
            !e.KeyModifiers.HasFlag(KeyModifiers.Meta))
        {
            return;
        }

        SetMainZoom(_mainZoomPercent + (e.Delta.Y >= 0 ? 10 : -10));
        e.Handled = true;
    }

    private void SetMainZoom(double percent)
    {
        double requested = Math.Clamp(Math.Round(percent / 10) * 10, 50, 200);
        _mainZoomPercent = requested;
        double factor = requested / 100;
        MainGridZoomHost.LayoutTransform = new ScaleTransform(factor, factor);
    }

    private async void MainTabs_SelectionChanged(object? sender, SelectionChangedEventArgs e)
    {
        int current = MainTabs.SelectedIndex;
        if (DataContext is not MainViewModel viewModel)
        {
            _previousTabIndex = current;
            return;
        }

        if (_previousTabIndex == 1 && current != 1)
        {
            DocumentShell.CommitEditor();
            DocumentShell.RememberCurrentView();
            viewModel.SetDocumentEditorActiveSheet(DocumentShell.ActiveWorksheetName);
            if (current == 0)
            {
                viewModel.RestoreMainSheetAfterDocument();
                RestoreMainGridState(viewModel);
            }
        }

        if (current == 1 && _previousTabIndex != 1)
        {
            CaptureMainGridState(viewModel);
            await viewModel.PrepareDocumentTabAsync();
            if (MainTabs.SelectedIndex != 1)
                return;
            viewModel.EnterDocumentTab();
            ConfigureDocumentShell(viewModel);
        }

        if (current == 2 && _previousTabIndex != 2)
        {
            await viewModel.RefreshWordSectionsAsync();
            await viewModel.RefreshWordFieldsAsync();
            _fieldSelectionTimer.Start();
        }
        else if (current != 2)
        {
            _fieldSelectionTimer.Stop();
        }

        _previousTabIndex = current;
    }

    private async void FieldSelectionTimer_Tick(object? sender, EventArgs e)
    {
        if (_syncingWordSelection ||
            MainTabs.SelectedIndex != 2 ||
            DataContext is not MainViewModel viewModel ||
            viewModel.RefreshWordFieldsCommand.IsRunning ||
            viewModel.ApplySelectedWordFieldCommand.IsRunning)
            return;

        _syncingWordSelection = true;
        try
        {
            WordFieldRowViewModel? previous = viewModel.SelectedWordField;
            WordFieldRowViewModel? selected = await viewModel.SyncSelectedWordFieldFromWordAsync();
            if (selected != null && !ReferenceEquals(previous, selected))
                WordFieldsGrid.ScrollIntoView(selected, null);
        }
        finally
        {
            _syncingWordSelection = false;
        }
    }

    private void WordDocumentCombo_KeyDown(object? sender, KeyEventArgs e)
    {
        if (e.Key != Key.Enter || sender is not AutoCompleteBox picker || DataContext is not MainViewModel viewModel)
            return;

        string text = picker.Text?.Trim() ?? string.Empty;
        WordDocumentOption? match = viewModel.WordDocuments.FirstOrDefault(item =>
                                        item.Name.Equals(text, StringComparison.OrdinalIgnoreCase))
                                    ?? viewModel.WordDocuments.FirstOrDefault(item =>
                                        item.Name.StartsWith(text, StringComparison.OrdinalIgnoreCase));
        if (match != null)
        {
            SelectWordDocument(picker, viewModel, match);
            e.Handled = true;
        }
    }

    private void WordDocumentCombo_PointerPressed(object? sender, PointerPressedEventArgs e)
    {
        if (sender is not AutoCompleteBox picker ||
            !e.GetCurrentPoint(picker).Properties.IsLeftButtonPressed)
        {
            return;
        }

        Dispatcher.UIThread.Post(OpenWordDocumentListPopup, DispatcherPriority.Background);
    }

    private void WordDocumentDropDown_Click(object? sender, RoutedEventArgs e)
        => OpenWordDocumentListPopup();

    private void OpenWordDocumentListPopup()
    {
        if (DataContext is not MainViewModel viewModel || viewModel.WordDocuments.Count == 0)
            return;

        WordDocumentListPopup.Width = Math.Max(240, WordDocumentPicker.Bounds.Width);
        WordDocumentList.SelectedItem = viewModel.SelectedWordDocument;
        WordDocumentListPopup.IsOpen = true;
        if (WordDocumentList.SelectedItem != null)
            WordDocumentList.ScrollIntoView(WordDocumentList.SelectedItem);
    }

    private void WordDocumentCombo_TextChanged(object? sender, TextChangedEventArgs e)
        => WordDocumentListPopup.IsOpen = false;

    private void WordDocumentList_Tapped(object? sender, TappedEventArgs e)
    {
        if (e.Source is not Visual source)
            return;

        ListBoxItem? item = source as ListBoxItem ??
                            source.GetVisualAncestors().OfType<ListBoxItem>().FirstOrDefault();
        if (item?.DataContext is WordDocumentOption document)
            ActivateWordDocumentListSelection(document);
    }

    private void WordDocumentList_KeyDown(object? sender, KeyEventArgs e)
    {
        if (e.Key is not (Key.Enter or Key.Space) ||
            sender is not ListBox { SelectedItem: WordDocumentOption document })
        {
            return;
        }

        ActivateWordDocumentListSelection(document);
        e.Handled = true;
    }

    private void ActivateWordDocumentListSelection(WordDocumentOption document)
    {
        if (DataContext is not MainViewModel viewModel)
            return;

        WordDocumentListPopup.IsOpen = false;
        SelectWordDocument(WordDocumentCombo, viewModel, document);
    }

    private void WordDocumentCombo_DropDownClosed(object? sender, EventArgs e)
    {
        if (sender is AutoCompleteBox picker)
            picker.FilterMode = AutoCompleteFilterMode.ContainsOrdinal;
    }

    private void WordDocumentCombo_SelectionChanged(object? sender, SelectionChangedEventArgs e)
    {
        if (sender is AutoCompleteBox { SelectedItem: WordDocumentOption document } &&
            DataContext is MainViewModel viewModel)
        {
            viewModel.SelectAndActivateWordDocument(document);
        }
    }

    private static void SelectWordDocument(
        AutoCompleteBox picker,
        MainViewModel viewModel,
        WordDocumentOption document)
    {
        if (ReferenceEquals(picker.SelectedItem, document))
        {
            viewModel.SelectAndActivateWordDocument(document);
            return;
        }

        picker.SelectedItem = document;
    }

    private void WordDocumentCombo_PointerWheelChanged(object? sender, PointerWheelEventArgs e)
    {
        if (sender is not AutoCompleteBox picker ||
            picker.IsDropDownOpen ||
            DataContext is not MainViewModel viewModel ||
            viewModel.WordDocuments.Count == 0)
        {
            return;
        }

        int current = picker.SelectedItem is WordDocumentOption selected
            ? viewModel.WordDocuments.IndexOf(selected)
            : viewModel.WordDocuments.IndexOf(viewModel.SelectedWordDocument!);
        if (current < 0)
            current = 0;

        int direction = e.Delta.Y < 0 ? 1 : -1;
        int next = Math.Clamp(current + direction, 0, viewModel.WordDocuments.Count - 1);
        WordDocumentOption document = viewModel.WordDocuments[next];
        SelectWordDocument(picker, viewModel, document);
        e.Handled = true;
    }

    private int GetCurrentSpreadsheetColumnIndex()
    {
        DataGridColumn? column = MainGrid.CurrentColumn;
        if (column == null)
            return 0;

        return Math.Max(0, column.DisplayIndex - 1);
    }
}
