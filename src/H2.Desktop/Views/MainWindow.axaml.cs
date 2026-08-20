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
using H2.Desktop.Controls;
using H2.Desktop.Services;
using H2.Desktop.ViewModels;
using H2.Documents;

namespace H2.Desktop.Views;

public partial class MainWindow : Window
{
    private MainViewModel? _attachedViewModel;
    private int _previousTabIndex;
    private bool _syncingWordSelection;
    private readonly DispatcherTimer _fieldSelectionTimer;
    private SpreadsheetRowViewModel? _contextInsertRow;
    private int _contextInsertColumnIndex = -1;
    private string _documentCellInput = string.Empty;
    private SpreadsheetCellViewModel? _selectedDocumentCell;
    private bool _syncingDocumentToolbar;
    private bool _syncingDocumentFormula;
    private bool _syncingDocumentHorizontalScroll;
    private string _currentDocumentTextColor = "#000000";
    private string _currentDocumentFillColor = "#FFF2CC";
    private double _mainZoomPercent = 100;
    private SpreadsheetCellViewModel? _mainSelectedCell;
    private readonly Dictionary<string, MainGridViewState> _mainGridStates =
        new(StringComparer.OrdinalIgnoreCase);
    private string? _configuredDocumentSheetName;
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
        KeyDown += MainWindow_KeyDown;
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
            _fieldSelectionTimer.Stop();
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

    private void GoMain_Click(object? sender, RoutedEventArgs e)
    {
        if (DataContext is MainViewModel viewModel)
            viewModel.SelectedTabIndex = 0;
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

    private void DocumentSheetButton_Click(object? sender, RoutedEventArgs e)
    {
        if (DataContext is not MainViewModel viewModel || sender is not Button { Tag: string sheetName })
            return;

        SelectDocumentSheet(viewModel, sheetName);
    }

    private void SelectDocumentSheet(MainViewModel viewModel, string sheetName)
    {
        if (string.IsNullOrWhiteSpace(sheetName))
            return;

        CaptureNativeColumnWidths(viewModel);
        DocumentViewport.PrepareForSheetChange();
        viewModel.SetDocumentEditorActiveSheet(sheetName);
        if (viewModel.UseLibreOfficeKit)
        {
            LibreOfficeSpreadsheet.PreferredSheetName = sheetName;
            LibreOfficeSpreadsheet.SelectSheet(sheetName);
        }
        else
        {
            viewModel.SelectSheet(sheetName);
            ConfigureDocumentViewport(viewModel, force: true);
        }
    }

    private void DocumentSheetList_Click(object? sender, RoutedEventArgs e)
    {
        if (DataContext is not MainViewModel viewModel || sender is not Control target)
            return;

        var menu = new ContextMenu { MaxHeight = 420, MinWidth = 160 };
        foreach (SheetButtonViewModel sheet in viewModel.DocumentSheetButtons)
        {
            string sheetName = sheet.Name;
            var item = new MenuItem
            {
                Header = sheet.IsSelected ? $"✓  {sheetName}" : $"    {sheetName}"
            };
            item.Click += (_, _) => SelectDocumentSheet(viewModel, sheetName);
            menu.Items.Add(item);
        }

        menu.Open(target);
    }

    private void DocumentAddSheet_Click(object? sender, RoutedEventArgs e)
    {
        if (DataContext is not MainViewModel viewModel)
            return;

        CaptureNativeColumnWidths(viewModel);
        DocumentViewport.CommitPendingEdit();
        DocumentViewport.PrepareForSheetChange();
        string? created = viewModel.AddDocumentWorksheet();
        if (string.IsNullOrWhiteSpace(created))
            return;

        viewModel.SetDocumentEditorActiveSheet(created);
        ConfigureDocumentViewport(viewModel, force: true);
        Dispatcher.UIThread.Post(() => ScrollDocumentSheetTabs(double.MaxValue));
    }

    private void DocumentSheetScrollLeft_Click(object? sender, RoutedEventArgs e)
        => ScrollDocumentSheetTabs(-120);

    private void DocumentSheetScrollRight_Click(object? sender, RoutedEventArgs e)
        => ScrollDocumentSheetTabs(120);

    private void ScrollDocumentSheetTabs(double delta)
    {
        double maximum = Math.Max(
            0,
            DocumentSheetScrollViewer.Extent.Width - DocumentSheetScrollViewer.Viewport.Width);
        double offset = Math.Clamp(DocumentSheetScrollViewer.Offset.X + delta, 0, maximum);
        DocumentSheetScrollViewer.Offset = new Vector(offset, DocumentSheetScrollViewer.Offset.Y);
    }

    private void DocumentFormatButton_Click(object? sender, RoutedEventArgs e)
    {
        if (sender is not Control { Tag: string command } || DataContext is not MainViewModel viewModel)
            return;

        if (!viewModel.UseLibreOfficeKit)
        {
            WorkbookCellFormatEdit edit = command switch
            {
                ".uno:Bold" => new WorkbookCellFormatEdit("", "", ToggleBold: true),
                ".uno:Italic" => new WorkbookCellFormatEdit("", "", ToggleItalic: true),
                ".uno:UnderlineSingle" => new WorkbookCellFormatEdit("", "", ToggleUnderline: true),
                ".uno:Strikeout" => new WorkbookCellFormatEdit("", "", ToggleStrike: true),
                ".uno:WrapText" => new WorkbookCellFormatEdit("", "", ToggleWrapText: true),
                ".uno:CommonAlignHorizontalCenter" => new WorkbookCellFormatEdit("", "", HorizontalAlignment: "center"),
                ".uno:CommonAlignRight" => new WorkbookCellFormatEdit("", "", HorizontalAlignment: "right"),
                ".uno:AlignTop" => new WorkbookCellFormatEdit("", "", VerticalAlignment: "top"),
                ".uno:AlignMiddle" => new WorkbookCellFormatEdit("", "", VerticalAlignment: "center"),
                ".uno:AlignBottom" => new WorkbookCellFormatEdit("", "", VerticalAlignment: "bottom"),
                _ => new WorkbookCellFormatEdit("", "", HorizontalAlignment: "left")
            };
            DocumentViewport.ApplyFormatToSelection(edit);
            SyncDocumentToolbar(_selectedDocumentCell);
            return;
        }

        LibreOfficeSpreadsheet.ExecuteUnoCommand(command);
    }

    private void DocumentFreezeButton_Click(object? sender, RoutedEventArgs e)
    {
        if (sender is not ToggleButton toggle ||
            DataContext is not MainViewModel { UseLibreOfficeKit: false } viewModel)
        {
            return;
        }

        CaptureNativeColumnWidths(viewModel);
        viewModel.SetFreezePaneEnabled(
            toggle.IsChecked == true,
            DocumentViewport.CurrentGridRow,
            DocumentViewport.CurrentColumn);
        ConfigureDocumentViewport(viewModel, force: true);
        toggle.IsChecked = viewModel.IsFreezePaneActive;
        DocumentViewport.Focus();
    }

    private void DocumentFontFamily_SelectionChanged(object? sender, SelectionChangedEventArgs e)
    {
        if (_syncingDocumentToolbar || sender is not ComboBox { SelectedItem: string fontFamily })
            return;

        if (DataContext is MainViewModel { UseLibreOfficeKit: false })
            DocumentViewport.ApplyFormatToSelection(new WorkbookCellFormatEdit("", "", FontName: fontFamily));
        else
            LibreOfficeSpreadsheet.SetFontFamily(fontFamily);
    }

    private void DocumentFontSize_SelectionChanged(object? sender, SelectionChangedEventArgs e)
    {
        if (_syncingDocumentToolbar || sender is not ComboBox { SelectedItem: double fontSize })
            return;

        if (DataContext is MainViewModel { UseLibreOfficeKit: false })
            DocumentViewport.ApplyFormatToSelection(new WorkbookCellFormatEdit("", "", FontSize: fontSize));
        else
            LibreOfficeSpreadsheet.SetFontSize(fontSize);
    }

    private void DocumentTextColorApply_Click(object? sender, RoutedEventArgs e)
        => ApplyDocumentTextColor(new WordFieldColorOption(_currentDocumentTextColor, _currentDocumentTextColor));

    private void DocumentTextColorSwatch_Click(object? sender, RoutedEventArgs e)
    {
        if (sender is not Button { DataContext: WordFieldColorOption color })
            return;

        ApplyDocumentTextColor(color);
        DocumentTextColorButton.Flyout?.Hide();
    }

    private void DocumentAutomaticTextColor_Click(object? sender, RoutedEventArgs e)
    {
        ApplyDocumentTextColor(new WordFieldColorOption("Automatic", "#000000"), remember: false);
        DocumentTextColorButton.Flyout?.Hide();
    }

    private void ApplyDocumentTextColor(WordFieldColorOption color, bool remember = true)
    {
        SetCurrentDocumentTextColor(color.Hex);
        if (DataContext is MainViewModel { UseLibreOfficeKit: false })
            DocumentViewport.ApplyFormatToSelection(new WorkbookCellFormatEdit("", "", FontColor: color.Hex));
        else
            LibreOfficeSpreadsheet.SetFontColor(color.Hex);

        if (remember && DataContext is MainViewModel viewModel)
            viewModel.RememberSpreadsheetColor(color);
    }

    private void DocumentFillColorApply_Click(object? sender, RoutedEventArgs e)
        => ApplyDocumentFillColor(new WordFieldColorOption(_currentDocumentFillColor, _currentDocumentFillColor));

    private void DocumentFillColorSwatch_Click(object? sender, RoutedEventArgs e)
    {
        if (sender is not Button { DataContext: WordFieldColorOption color })
            return;

        ApplyDocumentFillColor(color);
        DocumentFillColorButton.Flyout?.Hide();
    }

    private void DocumentNoFill_Click(object? sender, RoutedEventArgs e)
    {
        ApplyDocumentFillColor(new WordFieldColorOption("Khong mau", "#FFFFFF"), remember: false);
        DocumentFillColorButton.Flyout?.Hide();
    }

    private void ApplyDocumentFillColor(WordFieldColorOption color, bool remember = true)
    {
        SetCurrentDocumentFillColor(color.Hex);
        if (DataContext is MainViewModel { UseLibreOfficeKit: false })
            DocumentViewport.ApplyFormatToSelection(new WorkbookCellFormatEdit("", "", FillColor: color.Hex));
        else
            LibreOfficeSpreadsheet.SetCellBackground(color.Hex);

        if (remember && DataContext is MainViewModel viewModel)
            viewModel.RememberSpreadsheetColor(color);
    }

    private void SetCurrentDocumentTextColor(string? hex)
    {
        _currentDocumentTextColor = NormalizeColorHex(hex, "#000000");
        DocumentTextColorStrip.Background = new SolidColorBrush(Color.Parse(_currentDocumentTextColor));
    }

    private void SetCurrentDocumentFillColor(string? hex)
    {
        _currentDocumentFillColor = NormalizeColorHex(hex, "#FFFFFF");
        DocumentFillColorStrip.Background = new SolidColorBrush(Color.Parse(_currentDocumentFillColor));
    }

    private static string NormalizeColorHex(string? value, string fallback)
    {
        string candidate = (value ?? string.Empty).Trim();
        if (!candidate.StartsWith('#'))
            candidate = $"#{candidate}";
        return Color.TryParse(candidate, out _) ? candidate : fallback;
    }

    private async void DocumentCopy_Click(object? sender, RoutedEventArgs e)
        => await DocumentViewport.CopySelectionToClipboardAsync();

    private async void DocumentCut_Click(object? sender, RoutedEventArgs e)
        => await DocumentViewport.CutSelectionToClipboardAsync();

    private async void DocumentPaste_Click(object? sender, RoutedEventArgs e)
        => await DocumentViewport.PasteFromClipboardAsync();

    private void DocumentPasteSpecial_Click(object? sender, RoutedEventArgs e)
        => DocumentViewport.ShowPasteSpecial();

    private void DocumentFontSizeStep_Click(object? sender, RoutedEventArgs e)
    {
        if (sender is not Control { Tag: string direction } || _selectedDocumentCell == null)
            return;

        double delta = direction == "up" ? 1 : -1;
        double size = Math.Clamp(_selectedDocumentCell.FontSizeValue + delta, 6, 72);
        DocumentViewport.ApplyFormatToSelection(new WorkbookCellFormatEdit("", "", FontSize: size));
        SyncDocumentToolbar(_selectedDocumentCell);
    }

    private void DocumentNumberFormat_SelectionChanged(object? sender, SelectionChangedEventArgs e)
    {
        if (_syncingDocumentToolbar || DocumentViewport == null || DataContext is not MainViewModel ||
            sender is not ComboBox { SelectedItem: ComboBoxItem item } ||
            item.Tag is not string format)
        {
            return;
        }

        DocumentViewport.ApplyFormatToSelection(new WorkbookCellFormatEdit("", "", NumberFormat: format));
    }

    private void DocumentNumberButton_Click(object? sender, RoutedEventArgs e)
    {
        if (sender is Control { Tag: string format })
            DocumentViewport.ApplyFormatToSelection(new WorkbookCellFormatEdit("", "", NumberFormat: format));
    }

    private void DocumentFilter_TextChanged(object? sender, TextChangedEventArgs e)
    {
        if (DocumentViewport != null && sender is TextBox textBox)
            DocumentViewport.SetRowFilter(textBox.Text);
    }

    private void DocumentFormulaBox_KeyDown(object? sender, KeyEventArgs e)
    {
        if (e.Key == Key.Enter)
        {
            _documentCellInput = DocumentFormulaBox.Text ?? string.Empty;
            if (DataContext is MainViewModel { UseLibreOfficeKit: false } && _selectedDocumentCell != null)
            {
                DocumentViewport.ReplaceSelectedCellInput(_documentCellInput);
                DocumentViewport.EndFormulaBarReferenceMode();
            }
            else
            {
                LibreOfficeSpreadsheet.ReplaceCurrentCellInput(_documentCellInput);
            }
            e.Handled = true;
        }
        else if (e.Key == Key.Escape)
        {
            DocumentFormulaBox.Text = _documentCellInput;
            if (DataContext is MainViewModel { UseLibreOfficeKit: false })
            {
                DocumentViewport.EndFormulaBarReferenceMode();
                DocumentViewport.Focus();
            }
            else
                LibreOfficeSpreadsheet.Focus();
            e.Handled = true;
        }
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
        if (documentSession && viewModel.UseLibreOfficeKit)
        {
            try
            {
                await LibreOfficeSpreadsheet.SaveAsync();
                viewModel.RememberDocumentSheet(LibreOfficeSpreadsheet.CurrentPartName);
                viewModel.RefreshWorkbookAfterExternalEdit();
                return true;
            }
            catch (Exception ex)
            {
                viewModel.StatusMessage = $"LibreOfficeKit save error: {ex.Message}";
                return false;
            }
        }

        if (documentSession)
            DocumentViewport.CommitPendingEdit();
        CaptureNativeColumnWidths(viewModel);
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
        }

        _attachedViewModel = DataContext as MainViewModel;
        if (_attachedViewModel == null)
            return;

        _attachedViewModel.SheetGridChanged += ViewModel_SheetGridChanged;
        RebuildSheetGridColumns(_attachedViewModel);
    }

    private void ViewModel_SheetGridChanged(object? sender, EventArgs e)
    {
        if (sender is not MainViewModel viewModel)
            return;

        int activeTab = MainTabs.SelectedIndex;
        if (activeTab == 0)
        {
            RebuildGridColumns(MainGrid, viewModel, isReadOnly: true);
        }
        else if (activeTab == 1)
        {
            ConfigureDocumentViewport(viewModel, force: false);
        }
    }

    private void RebuildSheetGridColumns(MainViewModel viewModel)
    {
        int activeTab = MainTabs.SelectedIndex;
        if (activeTab == 0)
        {
            RebuildGridColumns(MainGrid, viewModel, isReadOnly: true);
        }
        else if (activeTab == 1)
        {
            ConfigureDocumentViewport(viewModel, force: true);
        }
    }

    private void ConfigureDocumentViewport(MainViewModel viewModel)
    {
        ConfigureDocumentViewport(viewModel, force: false);
    }

    private void ConfigureDocumentViewport(MainViewModel viewModel, bool force)
    {
        if (!force &&
            string.Equals(_configuredDocumentSheetName, viewModel.SelectedSheet, StringComparison.OrdinalIgnoreCase))
            return;

        IReadOnlyList<double?> widths = Enumerable.Range(0, viewModel.SheetColumnHeaders.Count)
            .Select(viewModel.GetActiveColumnWidth)
            .ToList();
        DocumentViewport.SetSheet(
            viewModel.SelectedSheet,
            viewModel.SheetColumnHeaders,
            viewModel.DocumentSpreadsheetRows,
            widths,
            viewModel.GetActiveFreezePane());
        _configuredDocumentSheetName = viewModel.SelectedSheet;
        SyncDocumentNavigationControls();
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

    private void DocumentViewport_ActiveCellChanged(
        object? sender,
        VirtualSpreadsheetActiveCellChangedEventArgs e)
    {
        _selectedDocumentCell = e.Cell;
        DocumentCellReferenceBox.Text = e.CellReference;
        _documentCellInput = _selectedDocumentCell.Input;
        if (!DocumentFormulaBox.IsFocused)
        {
            _syncingDocumentFormula = true;
            DocumentFormulaBox.Text = _documentCellInput;
            _syncingDocumentFormula = false;
        }
        SyncDocumentToolbar(_selectedDocumentCell);
    }

    private void DocumentViewport_FormulaReferencePointed(
        object? sender,
        VirtualSpreadsheetFormulaReferenceEventArgs e)
    {
        _syncingDocumentFormula = true;
        DocumentFormulaBox.Text = e.Formula;
        _syncingDocumentFormula = false;
        if (DocumentFormulaBox.IsFocused)
        {
            DocumentFormulaBox.CaretIndex = Math.Min(e.CaretIndex, DocumentFormulaBox.Text?.Length ?? 0);
            DocumentFormulaBox.SelectionStart = DocumentFormulaBox.CaretIndex;
            DocumentFormulaBox.SelectionEnd = DocumentFormulaBox.CaretIndex;
            DocumentFormulaBox.Focus();
        }
    }

    private void DocumentViewport_ColumnWidthsChanged(object? sender, EventArgs e)
    {
        if (DataContext is MainViewModel viewModel)
            viewModel.UpdateNativeColumnWidths(DocumentViewport.GetColumnWidths());
        SyncDocumentNavigationControls();
    }

    private void DocumentViewport_HorizontalScrollChanged(object? sender, EventArgs e)
        => SyncDocumentNavigationControls();

    private void DocumentViewport_ZoomChanged(object? sender, EventArgs e)
        => SyncDocumentNavigationControls();

    private void DocumentViewport_SizeChanged(object? sender, SizeChangedEventArgs e)
        => SyncDocumentNavigationControls();

    private void DocumentHorizontalScrollBar_ValueChanged(
        object? sender,
        RangeBaseValueChangedEventArgs e)
    {
        if (!_syncingDocumentHorizontalScroll)
            DocumentViewport.SetHorizontalOffset(e.NewValue);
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

    private void SyncDocumentNavigationControls()
    {
        _syncingDocumentHorizontalScroll = true;
        try
        {
            double maximum = DocumentViewport.HorizontalMaximum;
            DocumentHorizontalScrollBar.Maximum = maximum;
            DocumentHorizontalScrollBar.ViewportSize = DocumentViewport.HorizontalViewportSize;
            DocumentHorizontalScrollBar.LargeChange = Math.Max(48, DocumentViewport.HorizontalViewportSize * 0.9);
            DocumentHorizontalScrollBar.Value = Math.Clamp(DocumentViewport.HorizontalOffset, 0, maximum);
            DocumentHorizontalScrollBar.IsEnabled = maximum > 0;

        }
        finally
        {
            _syncingDocumentHorizontalScroll = false;
        }
    }

    private void DocumentViewport_ColumnExpansionRequested(
        object? sender,
        VirtualSpreadsheetColumnExpansionEventArgs e)
    {
        if (DataContext is MainViewModel viewModel)
            viewModel.EnsureNativeColumnCount(e.RequiredColumnCount);
    }

    private void DocumentViewport_GridExpansionRequested(
        object? sender,
        VirtualSpreadsheetGridExpansionEventArgs e)
    {
        if (DataContext is MainViewModel viewModel)
            viewModel.EnsureNativeGridSize(e.RequiredRowCount, e.RequiredColumnCount);
    }

    private void DocumentViewport_CellFormatPasteRequested(
        object? sender,
        VirtualSpreadsheetCellFormatEventArgs e)
    {
        if (DataContext is MainViewModel viewModel)
            viewModel.ApplyNativeCellFormatSnapshot(e.Cell, e.Format);
    }

    private void DocumentViewport_BatchEditStarted(object? sender, EventArgs e)
    {
        if (DataContext is MainViewModel viewModel)
            viewModel.BeginNativeBatchEdit();
    }

    private void DocumentViewport_BatchEditCompleted(object? sender, EventArgs e)
    {
        if (DataContext is MainViewModel viewModel)
            viewModel.EndNativeBatchEdit();
    }

    private void DocumentFormulaBox_GotFocus(object? sender, RoutedEventArgs e)
    {
        if (DataContext is MainViewModel { UseLibreOfficeKit: false })
            DocumentViewport.BeginFormulaBarReferenceMode(DocumentFormulaBox.Text ?? string.Empty);
    }

    private void DocumentFormulaBox_TextChanged(object? sender, TextChangedEventArgs e)
    {
        if (_syncingDocumentFormula || !DocumentFormulaBox.IsFocused ||
            DataContext is not MainViewModel { UseLibreOfficeKit: false })
        {
            return;
        }

        DocumentViewport.BeginFormulaBarReferenceMode(DocumentFormulaBox.Text ?? string.Empty);
    }

    private void SyncDocumentToolbar(SpreadsheetCellViewModel? cell)
    {
        if (cell == null || DataContext is not MainViewModel viewModel)
            return;

        _syncingDocumentToolbar = true;
        try
        {
            DocumentFontFamilyCombo.SelectedItem = viewModel.SpreadsheetFontFamilies
                .FirstOrDefault(value => value.Equals(cell.FontFamilyName, StringComparison.OrdinalIgnoreCase));
            DocumentFontSizeCombo.SelectedItem = viewModel.SpreadsheetFontSizes
                .OrderBy(value => Math.Abs(value - cell.FontSizeValue))
                .FirstOrDefault();
            SetCurrentDocumentTextColor(cell.ForegroundColor);
            SetCurrentDocumentFillColor(cell.BackgroundColor);
            DocumentBoldButton.IsChecked = cell.Format.Bold;
            DocumentItalicButton.IsChecked = cell.Format.Italic;
            DocumentUnderlineButton.IsChecked = cell.Format.Underline;
            DocumentStrikeButton.IsChecked = cell.Format.Strike;
            DocumentWrapButton.IsChecked = cell.Format.WrapText;
            DocumentNumberFormatCombo.SelectedItem = DocumentNumberFormatCombo.Items
                .OfType<ComboBoxItem>()
                .FirstOrDefault(item => string.Equals(
                    item.Tag as string,
                    cell.Format.NumberFormat ?? "General",
                    StringComparison.OrdinalIgnoreCase));
        }
        finally
        {
            _syncingDocumentToolbar = false;
        }
    }

    private void CaptureNativeColumnWidths(MainViewModel viewModel)
    {
        if (viewModel.UseLibreOfficeKit)
            return;
        viewModel.UpdateNativeColumnWidths(DocumentViewport.GetColumnWidths());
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
            DocumentViewport.PrepareForSheetChange();
            CaptureNativeColumnWidths(viewModel);
            if (current == 0)
            {
                viewModel.RestoreMainSheetAfterDocument();
                RestoreMainGridState(viewModel);
            }
        }

        if (current == 1 && _previousTabIndex != 1)
        {
            CaptureMainGridState(viewModel);
            DocumentViewport.PrepareForSheetChange();
            await viewModel.PrepareDocumentTabAsync();
            if (MainTabs.SelectedIndex != 1)
                return;
            viewModel.EnterDocumentTab();
            viewModel.SetDocumentEditorActiveSheet(viewModel.PreferredDocumentSheet);
            if (viewModel.UseLibreOfficeKit)
            {
                LibreOfficeSpreadsheet.PreferredSheetName = viewModel.PreferredDocumentSheet;
                LibreOfficeSpreadsheet.SelectSheet(viewModel.PreferredDocumentSheet);
            }
            else
            {
                ConfigureDocumentViewport(viewModel, force: false);
            }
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

    private void LibreOfficeSpreadsheet_SessionOpened(
        object? sender,
        LibreOfficeKitSessionEventArgs e)
    {
        if (DataContext is MainViewModel viewModel)
        {
            viewModel.SetLibreOfficeKitSessionReady(e.ActiveSheetName);
            string? target = viewModel.PreferredDocumentSheet;
            LibreOfficeSpreadsheet.PreferredSheetName = target;
            LibreOfficeSpreadsheet.SelectSheet(target);
            viewModel.SetDocumentEditorActiveSheet(LibreOfficeSpreadsheet.CurrentPartName);
        }
    }

    private void LibreOfficeSpreadsheet_ActiveSheetChanged(
        object? sender,
        LibreOfficeKitActiveSheetChangedEventArgs e)
    {
        if (DataContext is MainViewModel viewModel)
            viewModel.SetDocumentEditorActiveSheet(e.ActiveSheetName);
    }

    private void LibreOfficeSpreadsheet_ActiveCellChanged(
        object? sender,
        LibreOfficeKitActiveCellChangedEventArgs e)
    {
        DocumentCellReferenceBox.Text = string.IsNullOrWhiteSpace(e.CellReference)
            ? "-"
            : e.CellReference;
        _documentCellInput = e.Input;
        if (!DocumentFormulaBox.IsFocused)
            DocumentFormulaBox.Text = e.Input;
    }

    private void LibreOfficeSpreadsheet_SessionFailed(
        object? sender,
        LibreOfficeKitSessionFailedEventArgs e)
    {
        if (DataContext is MainViewModel viewModel)
            viewModel.UseNativeSpreadsheetEditor(e.Message);
    }

    private int GetCurrentSpreadsheetColumnIndex()
    {
        DataGridColumn? column = MainGrid.CurrentColumn;
        if (column == null)
            return 0;

        return Math.Max(0, column.DisplayIndex - 1);
    }
}
