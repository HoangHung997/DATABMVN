using System;
using System.Collections.Generic;
using System.Linq;
using Avalonia;
using Avalonia.Automation;
using Avalonia.Controls;
using Avalonia.Input;
using Avalonia.Interactivity;
using Avalonia.Layout;
using Avalonia.Media;
using Avalonia.VisualTree;
using NeraSpreadSheet.Avalonia;
using NeraSpreadSheet.Commands;
using NeraSpreadSheet.Core;
using NeraSpreadSheet.Editing;
using NeraSpreadSheet.Interaction;
using NeraSpreadSheet.Ribbon.Core;

namespace H2.Desktop.Controls;

public sealed partial class NeraSpreadsheetDocumentShell : UserControl, IDisposable
{
    private readonly ContentControl _ribbonSlot = new();
    private readonly NeraSpreadsheetSplitControl _spreadsheet = new();
    private readonly TextBox _addressBox = new()
    {
        IsReadOnly = true,
        MinWidth = 72,
        MaxWidth = 110,
        HorizontalContentAlignment = Avalonia.Layout.HorizontalAlignment.Center
    };
    private readonly TextBox _formulaBox = new()
    {
        AcceptsReturn = true,
        MinHeight = 30,
        MaxHeight = 96,
        TextWrapping = TextWrapping.Wrap
    };
    private readonly StackPanel _sheetTabs = new()
    {
        Orientation = Orientation.Horizontal,
        Spacing = 2
    };
    private readonly Dictionary<string, WorksheetViewState> _worksheetStates =
        new(StringComparer.OrdinalIgnoreCase);
    private readonly List<Window> _dialogs = [];
    private SpreadsheetSession? _session;
    private NeraRibbonControl? _ribbon;
    private RibbonRuntimeController? _ribbonRuntime;
    private Worksheet? _subscribedWorksheet;
    private string? _trackedWorksheetName;
    private bool _updatingFormula;
    private bool _restoringView;
    private bool _paneEventsAttached;
    private bool _attached;
    private bool _disposed;

    private readonly record struct WorksheetViewState(
        SelectionSnapshot Selection,
        double HorizontalOffset,
        double VerticalOffset,
        double Zoom);

    public NeraSpreadsheetDocumentShell()
    {
        var formulaBar = new Grid
        {
            ColumnDefinitions = new ColumnDefinitions("Auto,Auto,*"),
            ColumnSpacing = 5,
            Margin = new Thickness(4, 3)
        };
        formulaBar.Children.Add(_addressBox);
        var formulaLabel = new TextBlock
        {
            Text = "fx",
            FontStyle = FontStyle.Italic,
            VerticalAlignment = VerticalAlignment.Center
        };
        Grid.SetColumn(formulaLabel, 1);
        formulaBar.Children.Add(formulaLabel);
        Grid.SetColumn(_formulaBox, 2);
        formulaBar.Children.Add(_formulaBox);

        var sheetBar = new Border
        {
            Background = new SolidColorBrush(Color.Parse("#F3F4F6")),
            BorderBrush = new SolidColorBrush(Color.Parse("#C7CDD6")),
            BorderThickness = new Thickness(0, 1, 0, 0),
            Padding = new Thickness(4, 2)
        };
        sheetBar.Child = new ScrollViewer
        {
            HorizontalScrollBarVisibility = Avalonia.Controls.Primitives.ScrollBarVisibility.Auto,
            VerticalScrollBarVisibility = Avalonia.Controls.Primitives.ScrollBarVisibility.Disabled,
            Content = _sheetTabs
        };

        var root = new Grid
        {
            RowDefinitions = new RowDefinitions("Auto,Auto,*,Auto")
        };
        root.Children.Add(_ribbonSlot);
        Grid.SetRow(formulaBar, 1);
        root.Children.Add(formulaBar);
        Grid.SetRow(_spreadsheet, 2);
        root.Children.Add(_spreadsheet);
        Grid.SetRow(sheetBar, 3);
        root.Children.Add(sheetBar);
        Content = root;

        AutomationProperties.SetAutomationId(_formulaBox, "nera-document-formula-bar");
        AutomationProperties.SetName(_formulaBox, "Thanh công thức NeraSpreadSheet");
        AutomationProperties.SetAutomationId(_spreadsheet, "nera-document-spreadsheet");

        _formulaBox.GotFocus += FormulaBox_GotFocus;
        _formulaBox.TextChanged += FormulaBox_TextChanged;
        _formulaBox.PropertyChanged += FormulaBox_PropertyChanged;
        _formulaBox.AddHandler(InputElement.KeyDownEvent, FormulaBox_KeyDown, RoutingStrategies.Tunnel);
        _spreadsheet.ActivePaneChanged += Spreadsheet_ActivePaneChanged;
        _spreadsheet.InteractionFailed += Spreadsheet_InteractionFailed;
        AttachPaneEvents();
    }

    public SpreadsheetSession? Session
    {
        get => _session;
        set
        {
            VerifyUsable();
            if (ReferenceEquals(_session, value))
                return;

            DetachSession();
            DisposeRibbon();
            _worksheetStates.Clear();
            _session = value;
            _spreadsheet.Session = value;
            _trackedWorksheetName = value?.ActiveWorksheet.Name;

            if (value is not null)
            {
                AttachSession(value);
                if (_attached)
                    CreateRibbon(value);
                RestoreWorksheetView(value.ActiveWorksheet.Name);
            }

            BuildSheetTabs();
            RefreshFormulaBar();
        }
    }

    public NeraSpreadsheetSplitControl Spreadsheet => _spreadsheet;

    public NeraRibbonControl? Ribbon => _ribbon;

    public string? ActiveWorksheetName => _session?.ActiveWorksheet.Name;

    public event EventHandler? ActiveWorksheetChanged;

    public event EventHandler<SpreadsheetInteractionFailedEventArgs>? InteractionFailed;

    public event EventHandler? SaveRequested;

    public bool CommitEditor()
    {
        VerifyUsable();
        NeraSpreadsheetControl? editor = _spreadsheet.EditingSpreadsheet;
        bool committed = editor is null || editor.CommitEditor();
        RememberCurrentView();
        RefreshFormulaBar();
        return committed;
    }

    public void RememberCurrentView()
    {
        if (_disposed || _restoringView || _session is null ||
            string.IsNullOrWhiteSpace(_trackedWorksheetName) ||
            !string.Equals(
                _session.ActiveWorksheet.Name,
                _trackedWorksheetName,
                StringComparison.OrdinalIgnoreCase))
        {
            return;
        }

        NeraSpreadsheetControl viewport = _spreadsheet.ActiveSpreadsheet;
        _worksheetStates[_trackedWorksheetName] = new WorksheetViewState(
            _session.Selection.Capture(),
            viewport.ScrollSnapshot.OffsetX,
            viewport.ScrollSnapshot.OffsetY,
            viewport.Zoom);
    }

    public bool ActivateWorksheet(string? worksheetName)
    {
        VerifyUsable();
        if (_session is null || string.IsNullOrWhiteSpace(worksheetName))
            return false;

        Worksheet? worksheet = _session.Workbook.Worksheets.FirstOrDefault(candidate =>
            candidate.Name.Equals(worksheetName, StringComparison.OrdinalIgnoreCase));
        if (worksheet is null)
            return false;

        if (ReferenceEquals(_session.ActiveWorksheet, worksheet))
        {
            RestoreWorksheetView(worksheet.Name);
            RefreshFormulaBar();
            return true;
        }

        if (!CommitEditor())
            return false;

        RememberCurrentView();
        _session.ActivateWorksheet(worksheet);
        return true;
    }

    private void CreateRibbon(SpreadsheetSession session)
    {
        CommandRegistry registry = CreateFullRibbonCommandRegistry(session);
        RibbonDefinition definition = CreateHomeRibbonDefinition();
        _ribbonRuntime = new RibbonRuntimeController(definition, registry);
        _ribbon = new NeraRibbonControl(_ribbonRuntime) { ShowTopBar = false };
        _ribbon.BindShortcuts(this);
        _ribbon.CommandActivationFailed += Ribbon_CommandActivationFailed;
        _ribbonSlot.Content = _ribbon;
        RefreshRibbonRuntime();
    }

    private void AttachSession(SpreadsheetSession session)
    {
        session.Selection.Changed += Session_SelectionChanged;
        session.ActiveWorksheetChanged += Session_ActiveWorksheetChanged;
        SubscribeWorksheet(session.ActiveWorksheet);
    }

    private void DetachSession()
    {
        if (_session is not null)
        {
            _session.Selection.Changed -= Session_SelectionChanged;
            _session.ActiveWorksheetChanged -= Session_ActiveWorksheetChanged;
        }

        SubscribeWorksheet(null);
    }

    private void SubscribeWorksheet(Worksheet? worksheet)
    {
        if (_subscribedWorksheet is not null)
            _subscribedWorksheet.CellsChanged -= Worksheet_CellsChanged;
        _subscribedWorksheet = worksheet;
        if (_subscribedWorksheet is not null)
            _subscribedWorksheet.CellsChanged += Worksheet_CellsChanged;
    }

    private void AttachPaneEvents()
    {
        if (_paneEventsAttached)
            return;

        foreach (SpreadsheetSplitViewPane pane in Enum.GetValues<SpreadsheetSplitViewPane>())
        {
            NeraSpreadsheetControl viewport = _spreadsheet.GetPane(pane);
            viewport.EditorDraftChanged += Viewport_EditorDraftChanged;
            viewport.ViewportChanged += Viewport_ViewChanged;
            viewport.ZoomChanged += Viewport_ViewChanged;
        }

        _paneEventsAttached = true;
    }

    private void DetachPaneEvents()
    {
        if (!_paneEventsAttached)
            return;

        foreach (SpreadsheetSplitViewPane pane in Enum.GetValues<SpreadsheetSplitViewPane>())
        {
            NeraSpreadsheetControl viewport = _spreadsheet.GetPane(pane);
            viewport.EditorDraftChanged -= Viewport_EditorDraftChanged;
            viewport.ViewportChanged -= Viewport_ViewChanged;
            viewport.ZoomChanged -= Viewport_ViewChanged;
        }

        _paneEventsAttached = false;
    }

    private void Session_ActiveWorksheetChanged(object? sender, EventArgs e)
    {
        if (_session is null)
            return;

        _trackedWorksheetName = _session.ActiveWorksheet.Name;
        SubscribeWorksheet(_session.ActiveWorksheet);
        RestoreWorksheetView(_trackedWorksheetName);
        BuildSheetTabs();
        RefreshFormulaBar();
        RefreshRibbonRuntime();
        ActiveWorksheetChanged?.Invoke(this, EventArgs.Empty);
    }

    private void Session_SelectionChanged(object? sender, EventArgs e)
    {
        RememberCurrentView();
        RefreshFormulaBar();
        RefreshRibbonRuntime();
    }

    private void Worksheet_CellsChanged(object? sender, EventArgs e)
    {
        RefreshFormulaBar();
        RefreshRibbonRuntime();
    }

    private void Spreadsheet_ActivePaneChanged(object? sender, EventArgs e)
    {
        RememberCurrentView();
        RefreshFormulaBar();
    }

    private void Viewport_ViewChanged(object? sender, EventArgs e)
        => RememberCurrentView();

    private void Viewport_EditorDraftChanged(object? sender, EventArgs e)
        => RefreshFormulaBar();

    private void Spreadsheet_InteractionFailed(
        object? sender,
        SpreadsheetInteractionFailedEventArgs e)
        => InteractionFailed?.Invoke(this, e);

    private void Ribbon_CommandActivationFailed(
        object? sender,
        NeraAvaloniaCommandActivationFailedEventArgs e)
        => InteractionFailed?.Invoke(this, new SpreadsheetInteractionFailedEventArgs(e.Exception));

    private void BuildSheetTabs()
    {
        _sheetTabs.Children.Clear();
        if (_session is null)
            return;

        foreach (Worksheet worksheet in _session.Workbook.Worksheets)
        {
            string worksheetName = worksheet.Name;
            bool isActive = ReferenceEquals(worksheet, _session.ActiveWorksheet);
            var button = new Button
            {
                Content = worksheetName,
                Tag = worksheetName,
                MinWidth = 68,
                Padding = new Thickness(10, 4),
                Background = isActive
                    ? new SolidColorBrush(Color.Parse("#FFFFFF"))
                    : Brushes.Transparent,
                BorderBrush = isActive
                    ? new SolidColorBrush(Color.Parse("#16804A"))
                    : Brushes.Transparent,
                BorderThickness = isActive
                    ? new Thickness(0, 0, 0, 2)
                    : new Thickness(0)
            };
            button.Click += SheetTab_Click;
            _sheetTabs.Children.Add(button);
        }
    }

    private void SheetTab_Click(object? sender, RoutedEventArgs e)
    {
        if (sender is not Button { Tag: string worksheetName } || _session is null)
            return;

        Worksheet? worksheet = _session.Workbook.Worksheets.FirstOrDefault(candidate =>
            candidate.Name.Equals(worksheetName, StringComparison.OrdinalIgnoreCase));
        if (worksheet is null)
            return;

        NeraSpreadsheetControl editor = DraftOwner;
        if (editor.IsEditing && editor.EditorText.StartsWith('='))
            ShowFormulaReferencePicker(editor, worksheet);
        else
            ActivateWorksheet(worksheetName);
    }

    private void RestoreWorksheetView(string worksheetName)
    {
        if (_session is null || !_worksheetStates.TryGetValue(worksheetName, out WorksheetViewState state))
            return;

        _restoringView = true;
        try
        {
            _session.Selection.Restore(state.Selection);
            _spreadsheet.SetZoom(state.Zoom);
            _spreadsheet.ActiveSpreadsheet.ScrollTo(state.HorizontalOffset, state.VerticalOffset);
        }
        finally
        {
            _restoringView = false;
        }
    }

    private void FormulaBox_GotFocus(object? sender, RoutedEventArgs e)
    {
        if (_updatingFormula || _session is null)
            return;

        NeraSpreadsheetControl editor = DraftOwner;
        if (editor.BeginEdit(focusEditor: false))
            editor.SetFormulaAssistanceAnchor(_formulaBox);
        RefreshFormulaBar();
    }

    private void FormulaBox_TextChanged(object? sender, TextChangedEventArgs e)
        => PushFormulaDraft();

    private void FormulaBox_PropertyChanged(object? sender, AvaloniaPropertyChangedEventArgs e)
    {
        if (e.Property == TextBox.SelectionStartProperty ||
            e.Property == TextBox.SelectionEndProperty ||
            e.Property == TextBox.CaretIndexProperty)
        {
            PushFormulaDraft();
        }
    }

    private void FormulaBox_KeyDown(object? sender, KeyEventArgs e)
    {
        if (e.Handled || _session is null)
            return;

        NeraSpreadsheetControl editor = DraftOwner;
        if (editor.TryHandleFormulaAssistanceKey(e.Key, e.KeyModifiers))
        {
            e.Handled = true;
            RefreshFormulaBar();
            return;
        }

        if (e.Key == Key.Enter && e.KeyModifiers.HasFlag(KeyModifiers.Alt))
            return;
        if (e.Key is not (Key.Enter or Key.Escape))
            return;

        e.Handled = true;
        PushFormulaDraft();
        if (e.Key == Key.Escape)
            editor.CancelEditor();
        else
            editor.CommitEditor();
        editor.Focus();
        RefreshFormulaBar();
    }

    private void PushFormulaDraft()
    {
        if (_updatingFormula || !_formulaBox.IsFocused || _session is null ||
            _spreadsheet.EditingSpreadsheet is not { } editor)
        {
            return;
        }

        string text = _formulaBox.Text ?? string.Empty;
        editor.UpdateEditorDraft(
            text,
            Math.Clamp(_formulaBox.SelectionStart, 0, text.Length),
            Math.Clamp(_formulaBox.SelectionEnd, 0, text.Length));
    }

    private void RefreshFormulaBar()
    {
        if (_updatingFormula)
            return;

        _updatingFormula = true;
        try
        {
            if (_session is null)
            {
                _addressBox.Text = string.Empty;
                _formulaBox.Text = string.Empty;
                return;
            }

            NeraSpreadsheetControl owner = DraftOwner;
            SpreadsheetEditorDraft? draft = owner.CurrentEditorDraft;
            CellAddress address = draft?.Address ?? _session.Selection.ActiveCell;
            CellData cell = _session.ActiveWorksheet.GetCell(address);
            string text = draft?.Text ?? cell.Formula ?? cell.Value.ToString();
            _addressBox.Text = address.ToString();
            if (!string.Equals(_formulaBox.Text, text, StringComparison.Ordinal))
                _formulaBox.Text = text;
            if (draft is not null)
            {
                _formulaBox.CaretIndex = Math.Clamp(draft.CaretIndex, 0, text.Length);
                _formulaBox.SelectionStart = Math.Clamp(draft.SelectionStart, 0, text.Length);
                _formulaBox.SelectionEnd = Math.Clamp(draft.SelectionEnd, 0, text.Length);
            }
        }
        finally
        {
            _updatingFormula = false;
        }
    }

    private NeraSpreadsheetControl DraftOwner =>
        _spreadsheet.EditingSpreadsheet ?? _spreadsheet.ActiveSpreadsheet;

    private void ShowFormulaReferencePicker(
        NeraSpreadsheetControl editor,
        Worksheet worksheet)
    {
        PushFormulaDraft();
        var picker = new NeraFormulaReferencePicker(editor);
        picker.SelectWorksheet(worksheet);
        var window = new Window
        {
            Title = "Chọn tham chiếu từ trang tính",
            Width = 960,
            Height = 720,
            MinWidth = 500,
            MinHeight = 400,
            Content = picker
        };
        picker.Applied += (_, _) => window.Close();
        picker.Cancelled += (_, _) => window.Close();
        _dialogs.Add(window);
        window.Closed += (_, _) =>
        {
            _dialogs.Remove(window);
            picker.Dispose();
            if (!_disposed && editor.IsEditing)
            {
                RefreshFormulaBar();
                _formulaBox.Focus();
            }
        };

        if (TopLevel.GetTopLevel(this) is Window owner)
            window.Show(owner);
        else
            window.Show();
    }

    private void DisposeRibbon()
    {
        if (_ribbon is not null)
        {
            _ribbon.CommandActivationFailed -= Ribbon_CommandActivationFailed;
            _ribbon.Dispose();
        }

        _ribbonSlot.Content = null;
        _ribbon = null;
        _ribbonRuntime = null;
        _ribbonCommands = null;
    }

    protected override void OnAttachedToVisualTree(VisualTreeAttachmentEventArgs e)
    {
        base.OnAttachedToVisualTree(e);
        if (_disposed)
            return;

        _attached = true;
        if (_session is not null && _ribbon is null)
            CreateRibbon(_session);
    }

    protected override void OnDetachedFromVisualTree(VisualTreeAttachmentEventArgs e)
    {
        RememberCurrentView();
        _attached = false;
        base.OnDetachedFromVisualTree(e);
    }

    private void VerifyUsable()
    {
        VerifyAccess();
        ObjectDisposedException.ThrowIf(_disposed, this);
    }

    public void Dispose()
    {
        VerifyAccess();
        if (_disposed)
            return;

        RememberCurrentView();
        foreach (Window dialog in _dialogs.ToArray())
            dialog.Close();
        _dialogs.Clear();
        DetachSession();
        DisposeRibbon();
        _formulaBox.GotFocus -= FormulaBox_GotFocus;
        _formulaBox.TextChanged -= FormulaBox_TextChanged;
        _formulaBox.PropertyChanged -= FormulaBox_PropertyChanged;
        _formulaBox.RemoveHandler(InputElement.KeyDownEvent, FormulaBox_KeyDown);
        _spreadsheet.ActivePaneChanged -= Spreadsheet_ActivePaneChanged;
        _spreadsheet.InteractionFailed -= Spreadsheet_InteractionFailed;
        DetachPaneEvents();
        _spreadsheet.Dispose();
        _session = null;
        _disposed = true;
        GC.SuppressFinalize(this);
    }
}
