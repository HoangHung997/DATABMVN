using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Globalization;
using System.Linq;
using System.Threading.Tasks;
using Avalonia;
using Avalonia.Controls;
using Avalonia.Controls.Presenters;
using Avalonia.Controls.Primitives;
using Avalonia.Input;
using Avalonia.Input.Platform;
using Avalonia.Layout;
using Avalonia.Media;
using Avalonia.Threading;
using Avalonia.VisualTree;
using H2.Core;
using H2.Desktop.ViewModels;
using H2.Documents;

namespace H2.Desktop.Controls;

public sealed class VirtualSpreadsheetViewport : Panel
{
    private const double HeaderHeight = 28;
    private const double RowHeaderWidth = 42;
    private const double DefaultRowHeight = 24;
    private const double DefaultColumnWidth = 180;
    private const double ScrollbarSize = 12;
    private static readonly IBrush GridBrush = Brush.Parse("#CBD5E1");
    private static readonly IBrush HeaderBrush = Brush.Parse("#F1F5F9");
    private static readonly IBrush HeaderTextBrush = Brush.Parse("#334155");
    private static readonly IBrush SelectionBrush = Brush.Parse("#217346");
    private static readonly IBrush SelectionFillBrush = Brush.Parse("#20217346");
    private static readonly IBrush[] ReferenceBrushes =
    [
        Brush.Parse("#2563EB"),
        Brush.Parse("#DC2626"),
        Brush.Parse("#7C3AED"),
        Brush.Parse("#EA580C")
    ];

    private readonly SpreadsheetCommandState _commands = new();
    private readonly SpreadsheetSurface _surface;
    private readonly TextBox _editor;
    private readonly ListBox _suggestionList;
    private readonly Border _signatureBorder;
    private readonly TextBlock _signatureText;
    private readonly DispatcherTimer _copyBorderTimer;
    private readonly Dictionary<string, ViewportState> _sheetStates =
        new(StringComparer.OrdinalIgnoreCase);
    private static SpreadsheetClipboardPayload? _internalClipboard;
    private IReadOnlyList<string> _headers = Array.Empty<string>();
    private IReadOnlyList<SpreadsheetRowViewModel> _rows = Array.Empty<SpreadsheetRowViewModel>();
    private readonly List<double> _columnWidths = [];
    private readonly List<double> _columnOffsets = [0];
    private readonly List<double> _rowOffsets = [0];
    private readonly List<int> _visibleRowIndices = [];
    private readonly List<SpreadsheetRowViewModel> _subscribedRows = [];
    private string _sheetName = string.Empty;
    private double _offsetX;
    private double _offsetY;
    private ResizeAxis _resizeAxis;
    private int _resizeIndex = -1;
    private double _resizeStart;
    private double _resizeOriginal;
    private bool _syncingEditor;
    private bool _editorCaretVisibilityQueued;
    private double _editorTextOffsetY;
    private bool _formulaRangeDragging;
    private SpreadsheetCellPosition _formulaRangeAnchor;
    private SpreadsheetCellPosition _formulaRangeCurrent;
    private string _formulaRangeBase = string.Empty;
    private int _formulaRangeInsertStart;
    private int _formulaRangeSelectionLength;
    private bool _cellSelectionDragging;
    private SpreadsheetCellPosition _selectionAnchor;
    private SpreadsheetCellPosition _selectionEnd;
    private SelectionBounds? _copiedRange;
    private string _copiedSheetName = string.Empty;
    private double _copyDashOffset;
    private int _frozenRows;
    private int _frozenColumns;
    private ScrollAxis _scrollDragAxis;
    private double _scrollDragStartCoordinate;
    private double _scrollDragStartOffset;
    private double _zoomFactor = 1;
    private string _rowFilterText = string.Empty;

    public VirtualSpreadsheetViewport()
    {
        Focusable = true;
        ClipToBounds = true;
        Background = Brushes.White;
        InputMethod.SetIsInputMethodEnabled(this, true);

        _surface = new SpreadsheetSurface(this)
        {
            Focusable = false,
            ZIndex = 0
        };

        _editor = new TextBox
        {
            IsVisible = false,
            AcceptsReturn = true,
            TextWrapping = TextWrapping.Wrap,
            Padding = new Thickness(4, 1),
            BorderBrush = SelectionBrush,
            BorderThickness = new Thickness(2),
            Background = Brushes.White,
            ZIndex = 20
        };
        ScrollViewer.SetHorizontalScrollBarVisibility(_editor, ScrollBarVisibility.Disabled);
        ScrollViewer.SetVerticalScrollBarVisibility(_editor, ScrollBarVisibility.Hidden);
        _editor.TextChanged += Editor_TextChanged;
        _editor.AddHandler(
            KeyDownEvent,
            Editor_KeyDown,
            Avalonia.Interactivity.RoutingStrategies.Tunnel,
            handledEventsToo: true);
        _editor.PropertyChanged += Editor_PropertyChanged;
        _editor.LayoutUpdated += (_, _) => EnsureEditorCaretVisible();

        _suggestionList = new ListBox
        {
            IsVisible = false,
            Width = 330,
            MaxHeight = 210,
            Background = Brushes.White,
            BorderBrush = Brush.Parse("#94A3B8"),
            BorderThickness = new Thickness(1),
            ZIndex = 30
        };
        _suggestionList.DoubleTapped += (_, _) => AcceptSuggestion();

        _signatureText = new TextBlock
        {
            Margin = new Thickness(7, 4),
            Foreground = Brush.Parse("#334155"),
            TextWrapping = TextWrapping.Wrap
        };
        _signatureBorder = new Border
        {
            IsVisible = false,
            Width = 430,
            Background = Brush.Parse("#FFFDE7"),
            BorderBrush = Brush.Parse("#D4A72C"),
            BorderThickness = new Thickness(1),
            Child = _signatureText,
            ZIndex = 29
        };

        _copyBorderTimer = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(110) };
        _copyBorderTimer.Tick += (_, _) =>
        {
            _copyDashOffset = (_copyDashOffset + 1) % 8;
            InvalidateVisual();
        };

        Children.Add(_surface);
        Children.Add(_editor);
        Children.Add(_suggestionList);
        Children.Add(_signatureBorder);
    }

    public SpreadsheetCellViewModel? CurrentCell => GetCell(_commands.SelectedCell);

    public string CurrentCellReference => SpreadsheetFormulaParser.ToCellReference(_commands.SelectedCell);

    public int CurrentGridRow => _commands.SelectedCell.Row;

    public int CurrentColumn => _commands.SelectedCell.Column;

    public bool UseExternalHorizontalScrollbar { get; set; }

    public double ZoomPercent => Math.Round(_zoomFactor * 100);

    public double HorizontalOffset => _offsetX;

    public double HorizontalMaximum => Math.Max(
        0,
        (_columnOffsets.Count > 0 ? _columnOffsets[^1] : 0) - FrozenWidth - ScrollViewportWidth);

    public double HorizontalViewportSize => ScrollViewportWidth;

    public int VisibleRowCount => _visibleRowIndices.Count;

    public string RowFilterText => _rowFilterText;

    public event EventHandler<VirtualSpreadsheetActiveCellChangedEventArgs>? ActiveCellChanged;

    public event EventHandler? ColumnWidthsChanged;

    public event EventHandler<VirtualSpreadsheetColumnExpansionEventArgs>? ColumnExpansionRequested;

    public event EventHandler<VirtualSpreadsheetGridExpansionEventArgs>? GridExpansionRequested;

    public event EventHandler<VirtualSpreadsheetCellFormatEventArgs>? CellFormatPasteRequested;

    public event EventHandler? BatchEditStarted;

    public event EventHandler? BatchEditCompleted;

    public event EventHandler? HorizontalScrollChanged;

    public event EventHandler? ZoomChanged;

    public Task CopySelectionToClipboardAsync()
        => CopySelectionAsync();

    public async Task CutSelectionToClipboardAsync()
    {
        await CopySelectionAsync();
        ClearSelection();
    }

    public Task PasteFromClipboardAsync()
        => PasteAsync(SpreadsheetPasteMode.All);

    public void ShowPasteSpecial()
        => ShowPasteSpecialMenu();

    public void ApplyFormatToSelection(WorkbookCellFormatEdit edit)
    {
        SelectionBounds bounds = GetSelectionBounds();
        BatchEditStarted?.Invoke(this, EventArgs.Empty);
        try
        {
            for (int row = bounds.Top; row <= bounds.Bottom; row++)
            for (int column = bounds.Left; column <= bounds.Right; column++)
            {
                SpreadsheetCellViewModel? cell = GetCell(new SpreadsheetCellPosition(row, column));
                if (cell == null)
                    continue;

                cell.ApplyFormat(edit);
                CellFormatPasteRequested?.Invoke(
                    this,
                    new VirtualSpreadsheetCellFormatEventArgs(cell, cell.Format));
            }
        }
        finally
        {
            BatchEditCompleted?.Invoke(this, EventArgs.Empty);
        }

        RaiseActiveCellChanged();
        InvalidateVisual();
        Focus();
    }

    public void SetRowFilter(string? text)
    {
        string requested = text?.Trim() ?? string.Empty;
        if (string.Equals(requested, _rowFilterText, StringComparison.Ordinal))
            return;

        CommitPendingEdit();
        _rowFilterText = requested;
        BuildRowOffsets();

        if (_visibleRowIndices.Count > 0 && !_visibleRowIndices.Contains(_commands.SelectedCell.Row))
        {
            SpreadsheetCellPosition selected = new(
                _visibleRowIndices[0],
                Math.Clamp(_commands.SelectedCell.Column, 0, Math.Max(0, _columnWidths.Count - 1)));
            _commands.Select(selected);
            _selectionAnchor = selected;
            _selectionEnd = selected;
            RaiseActiveCellChanged();
        }

        _offsetY = 0;
        ClampOffsets();
        SaveViewportState();
        InvalidateArrange();
        InvalidateVisual();
    }

    public void SetSheet(
        string? sheetName,
        IReadOnlyList<string> headers,
        IReadOnlyList<SpreadsheetRowViewModel> rows,
        IReadOnlyList<double?> columnWidths,
        WorkbookFreezePane? freezePane = null)
    {
        SaveViewportState();
        UnsubscribeRows();

        _sheetName = sheetName ?? string.Empty;
        _headers = headers;
        _rows = rows;
        _frozenRows = Math.Clamp(freezePane?.FrozenRows ?? 0, 0, rows.Count);
        _frozenColumns = Math.Clamp(freezePane?.FrozenColumns ?? 0, 0, headers.Count);
        _columnWidths.Clear();
        for (int index = 0; index < headers.Count; index++)
        {
            double width = index < columnWidths.Count && columnWidths[index] is > 0
                ? columnWidths[index]!.Value
                : index == 0 ? 160 : DefaultColumnWidth;
            _columnWidths.Add(Math.Max(42, width));
        }

        BuildGeometry();
        SubscribeRows();

        if (_sheetStates.TryGetValue(_sheetName, out ViewportState? state) && state != null)
        {
            _commands.Select(ClampPosition(state.SelectedCell));
            _offsetX = state.OffsetX;
            _offsetY = state.OffsetY;
        }
        else
        {
            _commands.Select(new SpreadsheetCellPosition(0, 0));
            _offsetX = 0;
            _offsetY = 0;
        }

        _selectionAnchor = _commands.SelectedCell;
        _selectionEnd = _commands.SelectedCell;

        ClampOffsets();
        EndEditWithoutCommit();
        RaiseActiveCellChanged();
        InvalidateMeasure();
        InvalidateVisual();
        HorizontalScrollChanged?.Invoke(this, EventArgs.Empty);
        ZoomChanged?.Invoke(this, EventArgs.Empty);
    }

    public IReadOnlyList<double?> GetColumnWidths()
        => _columnWidths.Select(width => (double?)width).ToArray();

    public void SetHorizontalOffset(double offset)
    {
        double previous = _offsetX;
        _offsetX = offset;
        ClampOffsets();
        if (Math.Abs(previous - _offsetX) > 0.1)
        {
            SaveViewportState();
            InvalidateArrange();
            InvalidateVisual();
        }
        HorizontalScrollChanged?.Invoke(this, EventArgs.Empty);
    }

    public void SetZoomPercent(double percent)
    {
        double requested = Math.Clamp(Math.Round(percent / 10) * 10, 50, 200) / 100;
        if (Math.Abs(requested - _zoomFactor) < 0.001)
            return;

        double ratio = requested / _zoomFactor;
        _offsetX *= ratio;
        _offsetY *= ratio;
        _zoomFactor = requested;
        BuildGeometry();
        EnsureVisible(_commands.SelectedCell);
        if (_editor.IsVisible && CurrentCell is SpreadsheetCellViewModel editingCell)
            ApplyEditorFormat(editingCell);
        SaveViewportState();
        InvalidateArrange();
        InvalidateVisual();
        HorizontalScrollChanged?.Invoke(this, EventArgs.Empty);
        ZoomChanged?.Invoke(this, EventArgs.Empty);
    }

    public void PrepareForSheetChange()
    {
        CommitPendingEdit();
        SaveViewportState();
        UnsubscribeRows();
    }

    public void CommitPendingEdit()
    {
        if (_commands.IsEditing)
            CommitEdit();
    }

    public void SelectCell(int dataRowIndex, int columnIndex, bool bringIntoView = true)
    {
        SelectCell(new SpreadsheetCellPosition(dataRowIndex + 1, columnIndex), bringIntoView);
    }

    public void ReplaceSelectedCellInput(string input)
    {
        SpreadsheetCellViewModel? cell = CurrentCell;
        if (cell == null)
            return;

        cell.Input = input ?? string.Empty;
        RaiseActiveCellChanged();
        InvalidateVisual();
        Focus();
    }

    public void BeginFormulaBarReferenceMode(string input)
    {
        if (!_commands.IsEditing)
            _commands.BeginEdit(CurrentCell?.Input ?? string.Empty);
        _commands.SetEditBuffer(input);
        InvalidateVisual();
    }

    public void EndFormulaBarReferenceMode()
    {
        if (!_editor.IsVisible)
            EndEditWithoutCommit();
    }

    protected override Size MeasureOverride(Size availableSize)
    {
        _surface.Measure(availableSize);
        _editor.Measure(availableSize);
        _suggestionList.Measure(new Size(330, 210));
        _signatureBorder.Measure(new Size(430, 80));
        return availableSize;
    }

    protected override Size ArrangeOverride(Size finalSize)
    {
        _surface.Arrange(new Rect(finalSize));
        ArrangeOverlays(finalSize);
        return finalSize;
    }

    private void RenderSurface(DrawingContext context)
    {
        context.FillRectangle(Brushes.White, new Rect(Bounds.Size));
        if (_rows.Count == 0 || _headers.Count == 0)
            return;

        DrawCells(context);
        DrawReferenceBorders(context);
        DrawHeaders(context);
        DrawSelection(context);
        DrawCopiedRange(context);
        DrawScrollbars(context);
    }

    protected override void OnPointerPressed(PointerPressedEventArgs e)
    {
        base.OnPointerPressed(e);
        if (e.Source is Visual source &&
            (ReferenceEquals(source, _editor) ||
             ReferenceEquals(source, _suggestionList) ||
             ReferenceEquals(source, _signatureBorder) ||
             source.GetVisualAncestors().Any(ancestor =>
                 ReferenceEquals(ancestor, _editor) ||
                 ReferenceEquals(ancestor, _suggestionList) ||
                 ReferenceEquals(ancestor, _signatureBorder))))
        {
            return;
        }

        Point point = e.GetPosition(this);
        PointerPointProperties pointerProperties = e.GetCurrentPoint(this).Properties;

        if (pointerProperties.IsLeftButtonPressed && TryBeginScrollbarInteraction(point, e.Pointer))
        {
            e.Handled = true;
            return;
        }

        if (TryBeginResize(point, e.Pointer))
        {
            e.Handled = true;
            return;
        }

        SpreadsheetCellPosition? hit = HitTestCell(point);
        if (hit == null)
            return;

        if (_commands.IsFormulaEditing && !ReferenceEquals(e.Source, _editor))
        {
            BeginFormulaRangeDrag(hit.Value, e.Pointer);
            e.Handled = true;
            return;
        }

        if (_commands.IsEditing)
            CommitEdit();

        bool extend = e.KeyModifiers.HasFlag(KeyModifiers.Shift);
        SelectCell(hit.Value, bringIntoView: false, resetSelection: !extend);
        if (e.ClickCount >= 2)
            BeginEdit(replace: false);
        else
        {
            if (e.GetCurrentPoint(this).Properties.IsLeftButtonPressed)
            {
                _cellSelectionDragging = true;
                e.Pointer.Capture(this);
            }
            Focus();
        }

        e.Handled = true;
    }

    protected override void OnPointerMoved(PointerEventArgs e)
    {
        base.OnPointerMoved(e);
        if (_scrollDragAxis != ScrollAxis.None && e.Pointer.Captured == this)
        {
            UpdateScrollbarDrag(e.GetPosition(this));
            e.Handled = true;
            return;
        }
        if (_formulaRangeDragging && e.Pointer.Captured == this)
        {
            SpreadsheetCellPosition? hit = HitTestCell(e.GetPosition(this));
            if (hit != null && hit.Value != _formulaRangeCurrent)
            {
                _formulaRangeCurrent = hit.Value;
                UpdateFormulaRangeReference();
            }
            e.Handled = true;
            return;
        }

        if (_cellSelectionDragging && e.Pointer.Captured == this)
        {
            SpreadsheetCellPosition? hit = HitTestCell(e.GetPosition(this));
            if (hit != null && hit.Value != _selectionEnd)
            {
                _selectionEnd = hit.Value;
                _commands.Select(hit.Value);
                SaveViewportState();
                RaiseActiveCellChanged();
                InvalidateVisual();
            }
            e.Handled = true;
            return;
        }

        if (_resizeAxis == ResizeAxis.None || e.Pointer.Captured != this)
            return;

        Point point = e.GetPosition(this);
        double current = _resizeAxis == ResizeAxis.Column ? point.X : point.Y;
        double size = Math.Max(
            (_resizeAxis == ResizeAxis.Column ? 42 : 20) * _zoomFactor,
            _resizeOriginal + current - _resizeStart);
        if (_resizeAxis == ResizeAxis.Column)
        {
            _columnWidths[_resizeIndex] = size / _zoomFactor;
            BuildColumnOffsets();
            ColumnWidthsChanged?.Invoke(this, EventArgs.Empty);
        }
        else if (_resizeIndex >= 0 && _resizeIndex < _rows.Count)
        {
            _rows[_resizeIndex].Height = size / _zoomFactor;
            BuildRowOffsets();
        }

        InvalidateArrange();
        InvalidateVisual();
        e.Handled = true;
    }

    protected override void OnPointerReleased(PointerReleasedEventArgs e)
    {
        base.OnPointerReleased(e);
        if (_scrollDragAxis != ScrollAxis.None)
        {
            _scrollDragAxis = ScrollAxis.None;
            e.Pointer.Capture(null);
            e.Handled = true;
            return;
        }
        if (_formulaRangeDragging)
        {
            _formulaRangeDragging = false;
            e.Pointer.Capture(null);
            if (_editor.IsVisible)
                _editor.Focus();
            e.Handled = true;
            return;
        }


        if (_cellSelectionDragging)
        {
            _cellSelectionDragging = false;
            e.Pointer.Capture(null);
            e.Handled = true;
            return;
        }

        if (_resizeAxis == ResizeAxis.None)
            return;

        _resizeAxis = ResizeAxis.None;
        _resizeIndex = -1;
        e.Pointer.Capture(null);
        e.Handled = true;
    }

    protected override void OnPointerWheelChanged(PointerWheelEventArgs e)
    {
        base.OnPointerWheelChanged(e);
        if (e.KeyModifiers.HasFlag(KeyModifiers.Control) ||
            e.KeyModifiers.HasFlag(KeyModifiers.Meta))
        {
            SetZoomPercent(ZoomPercent + (e.Delta.Y >= 0 ? 10 : -10));
            e.Handled = true;
            return;
        }

        if (e.KeyModifiers.HasFlag(KeyModifiers.Shift))
            _offsetX -= e.Delta.Y * 72;
        else
            _offsetY -= e.Delta.Y * 54;

        ClampOffsets();
        HorizontalScrollChanged?.Invoke(this, EventArgs.Empty);
        InvalidateArrange();
        InvalidateVisual();
        e.Handled = true;
    }

    protected override void OnTextInput(TextInputEventArgs e)
    {
        base.OnTextInput(e);
        if (_commands.IsEditing || string.IsNullOrEmpty(e.Text) || e.Text.Any(char.IsControl))
            return;

        BeginEdit(replace: true, initialText: e.Text);
        e.Handled = true;
    }

    protected override void OnKeyDown(KeyEventArgs e)
    {
        base.OnKeyDown(e);
        if (_commands.IsEditing)
            return;

        if (e.Key == Key.Escape && _copiedRange.HasValue)
        {
            CancelCopyMode();
            e.Handled = true;
            return;
        }

        bool command = e.KeyModifiers.HasFlag(KeyModifiers.Control) ||
                       e.KeyModifiers.HasFlag(KeyModifiers.Meta);
        if (command && e.Key == Key.C)
        {
            _ = CopySelectionAsync();
            e.Handled = true;
            return;
        }

        if (command && e.Key == Key.V)
        {
            if (e.KeyModifiers.HasFlag(KeyModifiers.Shift))
                ShowPasteSpecialMenu();
            else
                _ = PasteAsync(SpreadsheetPasteMode.All);
            e.Handled = true;
            return;
        }

        if (e.Key is Key.F2 or Key.Enter)
        {
            BeginEdit(replace: false);
            e.Handled = true;
            return;
        }

        if (e.Key is Key.Delete or Key.Back)
        {
            ClearSelection();
            e.Handled = true;
            return;
        }

        (int Rows, int Columns)? delta = e.Key switch
        {
            Key.Left => (0, -1),
            Key.Right => (0, 1),
            Key.Up => (-1, 0),
            Key.Down => (1, 0),
            Key.Tab => (0, e.KeyModifiers.HasFlag(KeyModifiers.Shift) ? -1 : 1),
            _ => null
        };
        if (delta.HasValue)
        {
            MoveSelection(
                delta.Value.Rows,
                delta.Value.Columns,
                e.KeyModifiers.HasFlag(KeyModifiers.Shift) && e.Key != Key.Tab);
            e.Handled = true;
        }
    }

    private void DrawCells(DrawingContext context)
    {
        foreach (int rowIndex in VisibleRows())
        {
            double y = CellY(rowIndex);
            double height = RowHeight(rowIndex);
            SpreadsheetRowViewModel row = _rows[rowIndex];
            foreach (int columnIndex in VisibleColumns())
            {
                double x = CellX(columnIndex);
                double width = ColumnWidth(columnIndex);
                if (columnIndex >= row.Cells.Count)
                    continue;

                SpreadsheetCellViewModel cell = row.Cells[columnIndex];
                Rect rect = new(x, y, width, height);
                Rect pane = CellPaneViewport(rowIndex, columnIndex);
                if (!rect.Intersects(pane))
                    continue;
                using (context.PushClip(pane))
                {
                    context.FillRectangle(ParseBrush(cell.BackgroundColor, Brushes.White), rect);
                    DrawCellText(context, cell, rect);
                    context.DrawRectangle(null, new Pen(GridBrush, 1), rect);
                }
            }
        }
    }

    private void DrawCellText(DrawingContext context, SpreadsheetCellViewModel cell, Rect rect)
    {
        string text = cell.Value ?? string.Empty;
        if (text.Length == 0 || rect.Width < 8 || rect.Height < 6)
            return;

        FontStyle style = cell.Format.Italic ? FontStyle.Italic : FontStyle.Normal;
        FontWeight weight = cell.Format.Bold ? FontWeight.Bold : FontWeight.Normal;
        var formatted = new FormattedText(
            text,
            CultureInfo.CurrentCulture,
            FlowDirection.LeftToRight,
            new Typeface(cell.FontFamilyName, style, weight, FontStretch.Normal),
            Math.Max(5, cell.FontSizeValue * _zoomFactor),
            ParseBrush(cell.ForegroundColor, Brushes.Black))
        {
            MaxTextWidth = Math.Max(1, rect.Width - 8),
            MaxTextHeight = Math.Max(1, rect.Height - 4),
            Trimming = cell.Format.WrapText ? TextTrimming.None : TextTrimming.CharacterEllipsis,
            TextAlignment = cell.TextAlignmentValue
        };
        if (cell.Format.Underline)
            formatted.SetTextDecorations(TextDecorations.Underline);

        double y = cell.Format.VerticalAlignment?.Equals("top", StringComparison.OrdinalIgnoreCase) == true
            ? rect.Y + 2
            : cell.Format.VerticalAlignment?.Equals("bottom", StringComparison.OrdinalIgnoreCase) == true
                ? rect.Bottom - formatted.Height - 2
                : rect.Y + Math.Max(2, (rect.Height - formatted.Height) / 2);
        using (context.PushClip(new Rect(rect.X + 1, rect.Y + 1, rect.Width - 2, rect.Height - 2)))
            context.DrawText(formatted, new Point(rect.X + 4, y));
    }

    private void DrawHeaders(DrawingContext context)
    {
        context.FillRectangle(HeaderBrush, new Rect(0, 0, Bounds.Width, HeaderHeight));
        context.FillRectangle(HeaderBrush, new Rect(0, 0, RowHeaderWidth, Bounds.Height));

        foreach (int columnIndex in VisibleColumns())
        {
            double x = CellX(columnIndex);
            double width = ColumnWidth(columnIndex);
            Rect rect = new(x, 0, width, HeaderHeight);
            Rect pane = ColumnHeaderViewport(columnIndex);
            if (!rect.Intersects(pane))
                continue;
            using (context.PushClip(pane))
            {
                DrawCenteredText(
                    context,
                    SpreadsheetFormulaParser.ToColumnName(columnIndex),
                    rect,
                    HeaderTextBrush,
                    Math.Clamp(12 * _zoomFactor, 8, 18),
                    FontWeight.SemiBold);
                context.DrawRectangle(null, new Pen(GridBrush, 1), rect);
            }
        }

        foreach (int rowIndex in VisibleRows())
        {
            double y = CellY(rowIndex);
            double height = RowHeight(rowIndex);
            Rect rect = new(0, y, RowHeaderWidth, height);
            Rect pane = RowHeaderViewport(rowIndex);
            if (!rect.Intersects(pane))
                continue;
            using (context.PushClip(pane))
            {
                DrawCenteredText(
                    context,
                    (rowIndex + 1).ToString(CultureInfo.InvariantCulture),
                    rect,
                    HeaderTextBrush,
                    Math.Clamp(11 * _zoomFactor, 8, 16),
                    FontWeight.Normal);
                context.DrawRectangle(null, new Pen(GridBrush, 1), rect);
            }
        }

        context.FillRectangle(HeaderBrush, new Rect(0, 0, RowHeaderWidth, HeaderHeight));
        context.DrawRectangle(null, new Pen(GridBrush, 1), new Rect(0, 0, RowHeaderWidth, HeaderHeight));
        if (_frozenColumns > 0)
        {
            double x = RowHeaderWidth + FrozenWidth;
            context.DrawLine(new Pen(SelectionBrush, 2), new Point(x, 0), new Point(x, Bounds.Height - BottomScrollbarSize));
        }
        if (_frozenRows > 0)
        {
            double y = HeaderHeight + FrozenHeight;
            context.DrawLine(new Pen(SelectionBrush, 2), new Point(0, y), new Point(Bounds.Width - ScrollbarSize, y));
        }
    }

    private static void DrawCenteredText(
        DrawingContext context,
        string text,
        Rect rect,
        IBrush brush,
        double size,
        FontWeight weight)
    {
        var formatted = new FormattedText(
            text ?? string.Empty,
            CultureInfo.CurrentCulture,
            FlowDirection.LeftToRight,
            new Typeface("Arial", FontStyle.Normal, weight, FontStretch.Normal),
            size,
            brush)
        {
            MaxTextWidth = Math.Max(1, rect.Width - 4),
            MaxTextHeight = Math.Max(1, rect.Height - 2),
            TextAlignment = TextAlignment.Center,
            Trimming = TextTrimming.CharacterEllipsis
        };
        context.DrawText(formatted, new Point(rect.X + 2, rect.Y + Math.Max(1, (rect.Height - formatted.Height) / 2)));
    }

    private void DrawSelection(DrawingContext context)
    {
        List<Rect> ranges = RangeRectSegments(GetSelectionBounds()).ToList();
        if (ranges.Count == 0)
            return;

        foreach (Rect range in ranges)
        {
            context.FillRectangle(SelectionFillBrush, range.Deflate(1));
            context.DrawRectangle(null, new Pen(SelectionBrush, 2), range.Deflate(1));
        }
        Rect handleRange = ranges[^1];
        context.FillRectangle(
            SelectionBrush,
            new Rect(handleRange.Right - 4, handleRange.Bottom - 4, 6, 6));
    }

    private void DrawCopiedRange(DrawingContext context)
    {
        if (!_copiedRange.HasValue ||
            !_copiedSheetName.Equals(_sheetName, StringComparison.OrdinalIgnoreCase))
        {
            return;
        }

        var dashStyle = new DashStyle([4D, 3D], _copyDashOffset);
        foreach (Rect range in RangeRectSegments(_copiedRange.Value))
        {
            Rect border = range.Deflate(2);
            context.DrawRectangle(null, new Pen(Brushes.White, 3), border);
            context.DrawRectangle(null, new Pen(Brushes.Black, 1.5, dashStyle), border);
        }
    }

    private void DrawReferenceBorders(DrawingContext context)
    {
        if (!_commands.IsFormulaEditing)
            return;

        IReadOnlyList<SpreadsheetFormulaReference> references =
            SpreadsheetFormulaParser.FindReferences(_commands.EditBuffer);
        for (int index = 0; index < references.Count; index++)
        {
            SpreadsheetFormulaReference reference = references[index];
            if (!string.IsNullOrWhiteSpace(reference.SheetName) &&
                !reference.SheetName.Equals(_sheetName, StringComparison.OrdinalIgnoreCase))
            {
                continue;
            }

            var bounds = new SelectionBounds(
                Math.Min(reference.Start.Row, reference.End.Row),
                Math.Min(reference.Start.Column, reference.End.Column),
                Math.Max(reference.Start.Row, reference.End.Row),
                Math.Max(reference.Start.Column, reference.End.Column));
            foreach (Rect range in RangeRectSegments(bounds))
                context.DrawRectangle(null, new Pen(ReferenceBrushes[index % ReferenceBrushes.Length], 2), range.Deflate(2));
        }
    }

    private void DrawScrollbars(DrawingContext context)
    {
        if (!UseExternalHorizontalScrollbar)
        {
            ScrollMetrics? horizontal = GetScrollMetrics(ScrollAxis.Horizontal);
            if (horizontal.HasValue)
            {
                context.FillRectangle(Brush.Parse("#E2E8F0"), horizontal.Value.Track);
                context.FillRectangle(Brush.Parse("#64748B"), horizontal.Value.Thumb.Deflate(new Thickness(2, 3)));
            }
        }

        ScrollMetrics? vertical = GetScrollMetrics(ScrollAxis.Vertical);
        if (vertical.HasValue)
        {
            context.FillRectangle(Brush.Parse("#E2E8F0"), vertical.Value.Track);
            context.FillRectangle(Brush.Parse("#64748B"), vertical.Value.Thumb.Deflate(new Thickness(3, 2)));
        }
    }

    private void BeginEdit(bool replace, string? initialText = null)
    {
        SpreadsheetCellViewModel? cell = CurrentCell;
        if (cell == null)
            return;

        EnsureVisible(_commands.SelectedCell);
        _commands.BeginEdit(cell.Input, replace, initialText);
        _editorTextOffsetY = 0;
        TextPresenter? existingPresenter = _editor.GetVisualDescendants().OfType<TextPresenter>().FirstOrDefault();
        if (existingPresenter != null)
            existingPresenter.RenderTransform = null;
        _syncingEditor = true;
        _editor.Text = _commands.EditBuffer;
        _syncingEditor = false;
        ApplyEditorFormat(cell);
        _editor.IsVisible = true;
        UpdateSuggestions();
        InvalidateArrange();
        InvalidateVisual();
        _editor.Focus();
        _editor.CaretIndex = _editor.Text?.Length ?? 0;
        _editor.SelectionStart = _editor.CaretIndex;
        _editor.SelectionEnd = _editor.CaretIndex;
        QueueEditorCaretVisibility();
    }

    private void ApplyEditorFormat(SpreadsheetCellViewModel cell)
    {
        _editor.FontFamily = new FontFamily(cell.FontFamilyName);
        _editor.FontSize = Math.Max(5, cell.FontSizeValue * _zoomFactor);
        _editor.FontWeight = cell.FontWeightValue;
        _editor.FontStyle = cell.FontStyleValue;
        _editor.Foreground = ParseBrush(cell.ForegroundColor, Brushes.Black);
        _editor.Background = ParseBrush(cell.BackgroundColor, Brushes.White);
        _editor.TextAlignment = cell.TextAlignmentValue;
        _editor.TextWrapping = TextWrapping.Wrap;
    }

    private void CommitEdit(int moveRows = 0, int moveColumns = 0)
    {
        if (!_commands.IsEditing)
            return;

        SpreadsheetCellViewModel? cell = GetCell(_commands.EditCell);
        string input = _commands.Commit();
        if (cell != null)
            cell.Input = input;
        HideEditorOverlays();
        if (moveRows != 0 || moveColumns != 0)
            MoveSelection(moveRows, moveColumns);
        else
            RaiseActiveCellChanged();
        Focus();
        InvalidateVisual();
    }

    private void CancelEdit()
    {
        if (!_commands.IsEditing)
            return;

        _commands.Cancel();
        HideEditorOverlays();
        RaiseActiveCellChanged();
        Focus();
        InvalidateVisual();
    }

    private void EndEditWithoutCommit()
    {
        if (_commands.IsEditing)
            _commands.Cancel();
        HideEditorOverlays();
    }

    private void HideEditorOverlays()
    {
        _editor.IsVisible = false;
        _suggestionList.IsVisible = false;
        _signatureBorder.IsVisible = false;
    }

    private void Editor_TextChanged(object? sender, TextChangedEventArgs e)
    {
        if (_syncingEditor)
            return;

        _commands.SetEditBuffer(_editor.Text ?? string.Empty);
        FormulaReferencePointed?.Invoke(
            this,
            new VirtualSpreadsheetFormulaReferenceEventArgs(
                string.Empty,
                _commands.EditBuffer,
                _editor.CaretIndex));
        UpdateSuggestions();
        QueueEditorCaretVisibility();
        InvalidateVisual();
    }

    private void Editor_PropertyChanged(object? sender, AvaloniaPropertyChangedEventArgs e)
    {
        if (e.Property == TextBox.CaretIndexProperty && _editor.IsVisible)
            QueueEditorCaretVisibility();
    }

    private void QueueEditorCaretVisibility()
    {
        if (_editorCaretVisibilityQueued)
            return;

        _editorCaretVisibilityQueued = true;
        Dispatcher.UIThread.Post(() =>
        {
            _editorCaretVisibilityQueued = false;
            EnsureEditorCaretVisible();
        }, DispatcherPriority.Render);
    }

    private void EnsureEditorCaretVisible()
    {
        if (!_editor.IsVisible)
            return;

        TextPresenter? presenter = _editor.GetVisualDescendants().OfType<TextPresenter>().FirstOrDefault();
        if (presenter?.TextLayout == null || presenter.Bounds.Height <= 0)
            return;

        int caretIndex = Math.Clamp(_editor.CaretIndex, 0, (_editor.Text ?? string.Empty).Length);
        Rect caret = presenter.TextLayout.HitTestTextPosition(caretIndex);
        double targetOffset = _editorTextOffsetY;
        const double caretMargin = 2;
        if (caret.Top - caretMargin < targetOffset)
            targetOffset = caret.Top - caretMargin;
        else if (caret.Bottom + caretMargin > targetOffset + presenter.Bounds.Height)
            targetOffset = caret.Bottom + caretMargin - presenter.Bounds.Height;

        double maximumOffset = Math.Max(0, presenter.TextLayout.Height - presenter.Bounds.Height);
        targetOffset = Math.Clamp(targetOffset, 0, maximumOffset);
        if (Math.Abs(targetOffset - _editorTextOffsetY) > 0.1)
        {
            _editorTextOffsetY = targetOffset;
            presenter.RenderTransform = targetOffset > 0.1
                ? new TranslateTransform(0, -targetOffset)
                : null;
        }
    }

    private void Editor_KeyDown(object? sender, KeyEventArgs e)
    {
        if (e.Key == Key.Escape)
        {
            CancelEdit();
            e.Handled = true;
            return;
        }

        if (_suggestionList.IsVisible && e.Key is Key.Down or Key.Up)
        {
            int count = _suggestionList.ItemCount;
            if (count > 0)
            {
                int delta = e.Key == Key.Down ? 1 : -1;
                _suggestionList.SelectedIndex = Math.Clamp(_suggestionList.SelectedIndex + delta, 0, count - 1);
            }
            e.Handled = true;
            return;
        }

        if (_suggestionList.IsVisible && e.Key is Key.Enter or Key.Tab)
        {
            AcceptSuggestion();
            e.Handled = true;
            return;
        }

        if (e.Key == Key.Enter && e.KeyModifiers.HasFlag(KeyModifiers.Alt))
        {
            string text = _editor.Text ?? string.Empty;
            int start = Math.Min(_editor.SelectionStart, _editor.SelectionEnd);
            int length = Math.Abs(_editor.SelectionEnd - _editor.SelectionStart);
            _editor.Text = text.Remove(start, length).Insert(start, Environment.NewLine);
            _editor.CaretIndex = start + Environment.NewLine.Length;
            _editor.SelectionStart = _editor.CaretIndex;
            _editor.SelectionEnd = _editor.CaretIndex;
            _editor.TextWrapping = TextWrapping.Wrap;
            _commands.SetEditBuffer(_editor.Text ?? string.Empty);
            InvalidateArrange();
            e.Handled = true;
            return;
        }

        if (e.Key == Key.Enter)
        {
            _commands.SetEditBuffer(_editor.Text ?? string.Empty);
            CommitEdit(moveRows: e.KeyModifiers.HasFlag(KeyModifiers.Shift) ? -1 : 1);
            e.Handled = true;
        }
        else if (e.Key == Key.Tab)
        {
            CommitEdit(moveColumns: e.KeyModifiers.HasFlag(KeyModifiers.Shift) ? -1 : 1);
            e.Handled = true;
        }
    }

    private void UpdateSuggestions()
    {
        string input = _editor.Text ?? string.Empty;
        if (!_commands.IsFormulaEditing)
        {
            _suggestionList.IsVisible = false;
            _signatureBorder.IsVisible = false;
            return;
        }

        string prefix = SpreadsheetFormulaParser.GetFunctionPrefix(input, _editor.CaretIndex);
        IReadOnlyList<SpreadsheetFunctionInfo> suggestions = SpreadsheetFunctionCatalog.Suggest(prefix);
        _suggestionList.ItemsSource = suggestions;
        _suggestionList.SelectedIndex = suggestions.Count > 0 ? 0 : -1;
        _suggestionList.IsVisible = suggestions.Count > 0;

        SpreadsheetFunctionInfo? function = FindActiveFunction(input, _editor.CaretIndex);
        _signatureText.Text = function == null
            ? string.Empty
            : $"{function.Signature}\n{function.Description}";
        _signatureBorder.IsVisible = function != null;
        InvalidateArrange();
    }

    private static SpreadsheetFunctionInfo? FindActiveFunction(string input, int caret)
    {
        int open = input.LastIndexOf('(', Math.Clamp(caret - 1, 0, Math.Max(0, input.Length - 1)));
        if (open <= 0)
            return null;

        int start = open - 1;
        while (start >= 0 && (char.IsLetterOrDigit(input[start]) || input[start] is '_' or '.'))
            start--;
        string name = input[(start + 1)..open];
        return SpreadsheetFunctionCatalog.Suggest(name, 1)
            .FirstOrDefault(function => function.Name.Equals(name, StringComparison.OrdinalIgnoreCase));
    }

    private void AcceptSuggestion()
    {
        if (_suggestionList.SelectedItem is not SpreadsheetFunctionInfo function)
            return;

        string text = _editor.Text ?? string.Empty;
        int caret = _editor.CaretIndex;
        string prefix = SpreadsheetFormulaParser.GetFunctionPrefix(text, caret);
        int start = Math.Max(0, caret - prefix.Length);
        string replacement = function.Name + "(";
        _syncingEditor = true;
        _editor.Text = text.Remove(start, caret - start).Insert(start, replacement);
        _editor.CaretIndex = start + replacement.Length;
        _editor.SelectionStart = _editor.CaretIndex;
        _editor.SelectionEnd = _editor.CaretIndex;
        _syncingEditor = false;
        _commands.SetEditBuffer(_editor.Text ?? string.Empty);
        UpdateSuggestions();
        InvalidateVisual();
    }

    private void BeginFormulaRangeDrag(SpreadsheetCellPosition position, IPointer pointer)
    {
        _formulaRangeDragging = true;
        _formulaRangeAnchor = position;
        _formulaRangeCurrent = position;
        _formulaRangeBase = _commands.EditBuffer;
        _formulaRangeInsertStart = _editor.IsVisible
            ? _editor.SelectionStart
            : _commands.EditBuffer.Length;
        _formulaRangeSelectionLength = _editor.IsVisible
            ? _editor.SelectionEnd - _editor.SelectionStart
            : 0;
        pointer.Capture(this);
        UpdateFormulaRangeReference();
    }

    private void UpdateFormulaRangeReference()
    {
        string startReference = SpreadsheetFormulaParser.ToCellReference(_formulaRangeAnchor);
        string endReference = SpreadsheetFormulaParser.ToCellReference(_formulaRangeCurrent);
        string reference = _formulaRangeAnchor == _formulaRangeCurrent
            ? startReference
            : $"{startReference}:{endReference}";
        string formula = _formulaRangeBase
            .Remove(_formulaRangeInsertStart, _formulaRangeSelectionLength)
            .Insert(_formulaRangeInsertStart, reference);
        _commands.SetEditBuffer(formula);
        int caret = _formulaRangeInsertStart + reference.Length;
        if (_editor.IsVisible)
        {
            _syncingEditor = true;
            _editor.Text = _commands.EditBuffer;
            _editor.CaretIndex = caret;
            _editor.SelectionStart = _editor.CaretIndex;
            _editor.SelectionEnd = _editor.CaretIndex;
            _syncingEditor = false;
        }
        FormulaReferencePointed?.Invoke(
            this,
            new VirtualSpreadsheetFormulaReferenceEventArgs(
                reference,
                _commands.EditBuffer,
                caret));
        UpdateSuggestions();
        InvalidateVisual();
    }

    public event EventHandler<VirtualSpreadsheetFormulaReferenceEventArgs>? FormulaReferencePointed;

    private async Task CopySelectionAsync()
    {
        IClipboard? clipboard = TopLevel.GetTopLevel(this)?.Clipboard;
        if (clipboard == null)
            return;

        SelectionBounds bounds = GetSelectionBounds();
        _copiedRange = bounds;
        _copiedSheetName = _sheetName;
        _copyDashOffset = 0;
        _copyBorderTimer.Start();
        InvalidateVisual();
        var textRows = new List<IReadOnlyList<string>>();
        var cells = new List<IReadOnlyList<SpreadsheetClipboardCell>>();
        for (int row = bounds.Top; row <= bounds.Bottom; row++)
        {
            var textRow = new List<string>();
            var cellRow = new List<SpreadsheetClipboardCell>();
            for (int column = bounds.Left; column <= bounds.Right; column++)
            {
                SpreadsheetCellPosition position = new(row, column);
                SpreadsheetCellViewModel? cell = GetCell(position);
                textRow.Add(cell?.DisplayValue ?? string.Empty);
                cellRow.Add(new SpreadsheetClipboardCell(
                    cell?.Input ?? string.Empty,
                    cell?.DisplayValue ?? string.Empty,
                    cell?.Format ?? new WorkbookCellFormat(0),
                    position));
            }
            textRows.Add(textRow);
            cells.Add(cellRow);
        }

        string text = SpreadsheetClipboardCodec.Encode(textRows);
        _internalClipboard = new SpreadsheetClipboardPayload(text, cells);
        await clipboard.SetTextAsync(text);
    }

    private void CancelCopyMode()
    {
        _copiedRange = null;
        _copiedSheetName = string.Empty;
        _copyBorderTimer.Stop();
        InvalidateVisual();
    }

    private async Task PasteAsync(SpreadsheetPasteMode mode)
    {
        IClipboard? clipboard = TopLevel.GetTopLevel(this)?.Clipboard;
        if (clipboard == null)
            return;

        string? text = await clipboard.TryGetTextAsync();
        bool useInternal = _internalClipboard != null &&
                           string.Equals(_internalClipboard.Text, text, StringComparison.Ordinal);
        IReadOnlyList<IReadOnlyList<SpreadsheetClipboardCell>> source;
        if (useInternal)
        {
            source = _internalClipboard!.Cells;
        }
        else
        {
            if (mode == SpreadsheetPasteMode.Formatting)
                return;

            source = SpreadsheetClipboardCodec.Decode(text)
                .Select((row, rowIndex) =>
                    (IReadOnlyList<SpreadsheetClipboardCell>)row
                        .Select((value, columnIndex) => new SpreadsheetClipboardCell(
                            value,
                            value,
                            new WorkbookCellFormat(0),
                            new SpreadsheetCellPosition(rowIndex, columnIndex)))
                        .ToArray())
                .ToArray();
        }

        if (source.Count == 0)
            return;

        int sourceRows = source.Count;
        int sourceColumns = source.Max(row => row.Count);
        if (sourceColumns == 0)
            return;

        SelectionBounds selected = GetSelectionBounds();
        int selectedRows = selected.Bottom - selected.Top + 1;
        int selectedColumns = selected.Right - selected.Left + 1;
        int destinationRows = selectedRows > 1 || selectedColumns > 1
            ? Math.Max(selectedRows, sourceRows)
            : sourceRows;
        int destinationColumns = selectedRows > 1 || selectedColumns > 1
            ? Math.Max(selectedColumns, sourceColumns)
            : sourceColumns;
        SpreadsheetCellPosition destination = new(selected.Top, selected.Left);

        GridExpansionRequested?.Invoke(
            this,
            new VirtualSpreadsheetGridExpansionEventArgs(
                destination.Row + destinationRows,
                destination.Column + destinationColumns));

        BatchEditStarted?.Invoke(this, EventArgs.Empty);
        try
        {
            for (int rowOffset = 0; rowOffset < destinationRows; rowOffset++)
            {
                IReadOnlyList<SpreadsheetClipboardCell> sourceRow = source[rowOffset % sourceRows];
                if (sourceRow.Count == 0)
                    continue;

                for (int columnOffset = 0; columnOffset < destinationColumns; columnOffset++)
                {
                    SpreadsheetClipboardCell copied = sourceRow[columnOffset % sourceRow.Count];
                    SpreadsheetCellPosition targetPosition = new(
                        destination.Row + rowOffset,
                        destination.Column + columnOffset);
                    SpreadsheetCellViewModel? target = GetCell(targetPosition);
                    if (target == null)
                        continue;

                    if (mode is SpreadsheetPasteMode.All or SpreadsheetPasteMode.Formulas)
                    {
                        target.Input = useInternal
                            ? SpreadsheetFormulaTranslator.Translate(
                                copied.Input,
                                targetPosition.Row - copied.SourcePosition.Row,
                                targetPosition.Column - copied.SourcePosition.Column)
                            : copied.Value;
                    }
                    else if (mode == SpreadsheetPasteMode.Values)
                    {
                        target.Input = copied.Value;
                    }

                    if (useInternal && mode is SpreadsheetPasteMode.All or SpreadsheetPasteMode.Formatting)
                    {
                        target.ReplaceFormat(copied.Format);
                        CellFormatPasteRequested?.Invoke(
                            this,
                            new VirtualSpreadsheetCellFormatEventArgs(target, copied.Format));
                    }
                }
            }
        }
        finally
        {
            BatchEditCompleted?.Invoke(this, EventArgs.Empty);
        }

        _selectionAnchor = destination;
        _selectionEnd = new SpreadsheetCellPosition(
            destination.Row + destinationRows - 1,
            destination.Column + destinationColumns - 1);
        _commands.Select(destination);
        EnsureVisible(destination);
        SaveViewportState();
        RaiseActiveCellChanged();
        InvalidateVisual();
        Focus();
    }

    private void ShowPasteSpecialMenu()
    {
        var menu = new ContextMenu();
        menu.Items.Add(CreatePasteMenuItem("Dán tất cả", SpreadsheetPasteMode.All));
        menu.Items.Add(CreatePasteMenuItem("Chỉ giá trị", SpreadsheetPasteMode.Values));
        menu.Items.Add(CreatePasteMenuItem("Công thức", SpreadsheetPasteMode.Formulas));
        menu.Items.Add(CreatePasteMenuItem("Định dạng", SpreadsheetPasteMode.Formatting));
        menu.Open(this);
    }

    private MenuItem CreatePasteMenuItem(string header, SpreadsheetPasteMode mode)
    {
        var item = new MenuItem { Header = header };
        item.Click += (_, _) => _ = PasteAsync(mode);
        return item;
    }

    private void ClearSelection()
    {
        SelectionBounds bounds = GetSelectionBounds();
        BatchEditStarted?.Invoke(this, EventArgs.Empty);
        try
        {
            for (int row = bounds.Top; row <= bounds.Bottom; row++)
            for (int column = bounds.Left; column <= bounds.Right; column++)
            {
                SpreadsheetCellViewModel? cell = GetCell(new SpreadsheetCellPosition(row, column));
                if (cell != null)
                    cell.Input = string.Empty;
            }
        }
        finally
        {
            BatchEditCompleted?.Invoke(this, EventArgs.Empty);
        }
        RaiseActiveCellChanged();
        InvalidateVisual();
    }

    private SelectionBounds GetSelectionBounds()
        => new(
            Math.Min(_selectionAnchor.Row, _selectionEnd.Row),
            Math.Min(_selectionAnchor.Column, _selectionEnd.Column),
            Math.Max(_selectionAnchor.Row, _selectionEnd.Row),
            Math.Max(_selectionAnchor.Column, _selectionEnd.Column));

    private IEnumerable<Rect> RangeRectSegments(SelectionBounds bounds)
    {
        if (_rows.Count == 0 || _columnWidths.Count == 0)
            yield break;

        int top = Math.Clamp(bounds.Top, 0, _rows.Count - 1);
        int bottom = Math.Clamp(bounds.Bottom, 0, _rows.Count - 1);
        int left = Math.Clamp(bounds.Left, 0, _columnWidths.Count - 1);
        int right = Math.Clamp(bounds.Right, 0, _columnWidths.Count - 1);

        foreach ((int Start, int End, bool Frozen) rowSection in SplitRange(top, bottom, _frozenRows))
        foreach ((int Start, int End, bool Frozen) columnSection in SplitRange(left, right, _frozenColumns))
        {
            double x = RowHeaderWidth + _columnOffsets[columnSection.Start] -
                       (columnSection.Frozen ? 0 : _offsetX);
            double y = HeaderHeight + _rowOffsets[rowSection.Start] -
                       (rowSection.Frozen ? 0 : _offsetY);
            double rangeRight = RowHeaderWidth + _columnOffsets[columnSection.End + 1] -
                                (columnSection.Frozen ? 0 : _offsetX);
            double rangeBottom = HeaderHeight + _rowOffsets[rowSection.End + 1] -
                                 (rowSection.Frozen ? 0 : _offsetY);
            Rect range = new(x, y, rangeRight - x, rangeBottom - y);
            Rect pane = PaneViewport(rowSection.Frozen, columnSection.Frozen);
            Rect? clipped = IntersectRect(range, pane);
            if (clipped.HasValue)
                yield return clipped.Value;
        }
    }

    private static IEnumerable<(int Start, int End, bool Frozen)> SplitRange(
        int start,
        int end,
        int frozenCount)
    {
        if (start < frozenCount)
            yield return (start, Math.Min(end, frozenCount - 1), true);
        if (end >= frozenCount)
            yield return (Math.Max(start, frozenCount), end, false);
    }

    private void SelectCell(
        SpreadsheetCellPosition position,
        bool bringIntoView,
        bool resetSelection = true)
    {
        SpreadsheetCellPosition clamped = ClampPosition(position);
        _commands.Select(clamped);
        if (resetSelection)
            _selectionAnchor = clamped;
        _selectionEnd = clamped;
        if (bringIntoView)
            EnsureVisible(clamped);
        SaveViewportState();
        RaiseActiveCellChanged();
        InvalidateArrange();
        InvalidateVisual();
    }

    private void MoveSelection(int rows, int columns, bool extendSelection = false)
    {
        int targetColumn = _commands.SelectedCell.Column + columns;
        if (targetColumn >= _columnWidths.Count)
        {
            ColumnExpansionRequested?.Invoke(
                this,
                new VirtualSpreadsheetColumnExpansionEventArgs(targetColumn + 1));
        }

        SelectCell(new SpreadsheetCellPosition(
            _commands.SelectedCell.Row + rows,
            targetColumn), bringIntoView: true, resetSelection: !extendSelection);
    }

    private void RaiseActiveCellChanged()
    {
        SpreadsheetCellViewModel? cell = CurrentCell;
        if (cell == null)
            return;

        ActiveCellChanged?.Invoke(
            this,
            new VirtualSpreadsheetActiveCellChangedEventArgs(
                cell,
                cell.RowIndex,
                cell.ColumnIndex,
                CurrentCellReference,
                cell.Input));
    }

    private double FrozenWidth => _columnOffsets.Count == 0
        ? 0
        : _columnOffsets[Math.Clamp(_frozenColumns, 0, _columnOffsets.Count - 1)];

    private double FrozenHeight => _rowOffsets.Count == 0
        ? 0
        : _rowOffsets[Math.Clamp(_frozenRows, 0, _rowOffsets.Count - 1)];

    private double ScrollViewportWidth
        => Math.Max(1, Bounds.Width - RowHeaderWidth - ScrollbarSize - FrozenWidth);

    private double ScrollViewportHeight
        => Math.Max(1, Bounds.Height - HeaderHeight - BottomScrollbarSize - FrozenHeight);

    private double BottomScrollbarSize => UseExternalHorizontalScrollbar ? 0 : ScrollbarSize;

    private double ColumnWidth(int index) => _columnWidths[index] * _zoomFactor;

    private double CellX(int columnIndex)
        => RowHeaderWidth + _columnOffsets[columnIndex] -
           (columnIndex < _frozenColumns ? 0 : _offsetX);

    private double CellY(int rowIndex)
        => HeaderHeight + _rowOffsets[rowIndex] -
           (rowIndex < _frozenRows ? 0 : _offsetY);

    private IEnumerable<int> VisibleColumns()
    {
        int frozenCount = Math.Min(_frozenColumns, _columnWidths.Count);
        for (int column = 0; column < frozenCount; column++)
            yield return column;

        if (frozenCount >= _columnWidths.Count)
            yield break;

        int first = Math.Max(frozenCount, FindIndex(_columnOffsets, FrozenWidth + _offsetX));
        double right = Bounds.Width - ScrollbarSize;
        for (int column = first; column < _columnWidths.Count; column++)
        {
            double x = CellX(column);
            if (x >= right)
                yield break;
            if (x + ColumnWidth(column) > RowHeaderWidth + FrozenWidth)
                yield return column;
        }
    }

    private IEnumerable<int> VisibleRows()
    {
        double bottom = Bounds.Height - BottomScrollbarSize;
        foreach (int row in _visibleRowIndices)
        {
            bool frozen = row < _frozenRows;
            double y = CellY(row);
            if (!frozen && y >= bottom)
                yield break;
            if (frozen || y + RowHeight(row) > HeaderHeight + FrozenHeight)
                yield return row;
        }
    }

    private Rect CellPaneViewport(int rowIndex, int columnIndex)
        => PaneViewport(rowIndex < _frozenRows, columnIndex < _frozenColumns);

    private Rect PaneViewport(bool frozenRow, bool frozenColumn)
    {
        double viewportRight = Math.Max(RowHeaderWidth, Bounds.Width - ScrollbarSize);
        double viewportBottom = Math.Max(HeaderHeight, Bounds.Height - BottomScrollbarSize);
        double freezeRight = Math.Min(RowHeaderWidth + FrozenWidth, viewportRight);
        double freezeBottom = Math.Min(HeaderHeight + FrozenHeight, viewportBottom);
        double left = frozenColumn ? RowHeaderWidth : RowHeaderWidth + FrozenWidth;
        double top = frozenRow ? HeaderHeight : HeaderHeight + FrozenHeight;
        double right = frozenColumn
            ? freezeRight
            : viewportRight;
        double bottom = frozenRow
            ? freezeBottom
            : viewportBottom;
        left = Math.Min(left, viewportRight);
        top = Math.Min(top, viewportBottom);
        return new Rect(left, top, Math.Max(0, right - left), Math.Max(0, bottom - top));
    }

    private Rect ColumnHeaderViewport(int columnIndex)
    {
        bool frozen = columnIndex < _frozenColumns;
        double viewportRight = Math.Max(RowHeaderWidth, Bounds.Width - ScrollbarSize);
        double freezeRight = Math.Min(RowHeaderWidth + FrozenWidth, viewportRight);
        double left = frozen ? RowHeaderWidth : RowHeaderWidth + FrozenWidth;
        double right = frozen ? freezeRight : viewportRight;
        left = Math.Min(left, viewportRight);
        return new Rect(left, 0, Math.Max(0, right - left), HeaderHeight);
    }

    private Rect RowHeaderViewport(int rowIndex)
    {
        bool frozen = rowIndex < _frozenRows;
        double viewportBottom = Math.Max(HeaderHeight, Bounds.Height - BottomScrollbarSize);
        double freezeBottom = Math.Min(HeaderHeight + FrozenHeight, viewportBottom);
        double top = frozen ? HeaderHeight : HeaderHeight + FrozenHeight;
        double bottom = frozen ? freezeBottom : viewportBottom;
        top = Math.Min(top, viewportBottom);
        return new Rect(0, top, RowHeaderWidth, Math.Max(0, bottom - top));
    }

    private static Rect? IntersectRect(Rect left, Rect right)
    {
        double x = Math.Max(left.X, right.X);
        double y = Math.Max(left.Y, right.Y);
        double edgeRight = Math.Min(left.Right, right.Right);
        double edgeBottom = Math.Min(left.Bottom, right.Bottom);
        return edgeRight > x && edgeBottom > y
            ? new Rect(x, y, edgeRight - x, edgeBottom - y)
            : null;
    }

    private bool TryBeginScrollbarInteraction(Point point, IPointer pointer)
    {
        if (!pointer.IsPrimary)
            return false;

        IReadOnlyList<ScrollAxis> axes = UseExternalHorizontalScrollbar
            ? [ScrollAxis.Vertical]
            : [ScrollAxis.Horizontal, ScrollAxis.Vertical];
        foreach (ScrollAxis axis in axes)
        {
            ScrollMetrics? metrics = GetScrollMetrics(axis);
            if (!metrics.HasValue || !metrics.Value.Track.Contains(point))
                continue;

            if (metrics.Value.Thumb.Contains(point))
            {
                _scrollDragAxis = axis;
                _scrollDragStartCoordinate = axis == ScrollAxis.Horizontal ? point.X : point.Y;
                _scrollDragStartOffset = axis == ScrollAxis.Horizontal ? _offsetX : _offsetY;
                pointer.Capture(this);
            }
            else
            {
                double coordinate = axis == ScrollAxis.Horizontal ? point.X : point.Y;
                double thumbStart = axis == ScrollAxis.Horizontal
                    ? metrics.Value.Thumb.X
                    : metrics.Value.Thumb.Y;
                double page = metrics.Value.ViewportExtent * (coordinate < thumbStart ? -1 : 1);
                if (axis == ScrollAxis.Horizontal)
                    _offsetX += page;
                else
                    _offsetY += page;
                ClampOffsets();
                SaveViewportState();
                InvalidateArrange();
                InvalidateVisual();
                HorizontalScrollChanged?.Invoke(this, EventArgs.Empty);
            }
            return true;
        }

        return false;
    }

    private void UpdateScrollbarDrag(Point point)
    {
        ScrollMetrics? metrics = GetScrollMetrics(_scrollDragAxis);
        if (!metrics.HasValue)
            return;

        double coordinate = _scrollDragAxis == ScrollAxis.Horizontal ? point.X : point.Y;
        double trackExtent = _scrollDragAxis == ScrollAxis.Horizontal
            ? metrics.Value.Track.Width
            : metrics.Value.Track.Height;
        double thumbExtent = _scrollDragAxis == ScrollAxis.Horizontal
            ? metrics.Value.Thumb.Width
            : metrics.Value.Thumb.Height;
        double available = Math.Max(1, trackExtent - thumbExtent);
        double offset = _scrollDragStartOffset +
                        (coordinate - _scrollDragStartCoordinate) * metrics.Value.MaxOffset / available;
        if (_scrollDragAxis == ScrollAxis.Horizontal)
            _offsetX = offset;
        else
            _offsetY = offset;
        ClampOffsets();
        SaveViewportState();
        InvalidateArrange();
        InvalidateVisual();
        HorizontalScrollChanged?.Invoke(this, EventArgs.Empty);
    }

    private ScrollMetrics? GetScrollMetrics(ScrollAxis axis)
    {
        if (_columnOffsets.Count < 2 || _rowOffsets.Count < 2)
            return null;

        bool horizontal = axis == ScrollAxis.Horizontal;
        double viewport = horizontal ? ScrollViewportWidth : ScrollViewportHeight;
        double content = horizontal
            ? _columnOffsets[^1] - FrozenWidth
            : _rowOffsets[^1] - FrozenHeight;
        double maxOffset = Math.Max(0, content - viewport);
        if (maxOffset <= 0)
            return null;

        Rect track = horizontal
            ? new Rect(RowHeaderWidth + FrozenWidth, Bounds.Height - ScrollbarSize, viewport, ScrollbarSize)
            : new Rect(Bounds.Width - ScrollbarSize, HeaderHeight + FrozenHeight, ScrollbarSize, viewport);
        double trackExtent = horizontal ? track.Width : track.Height;
        double thumbExtent = Math.Min(trackExtent, Math.Max(32, trackExtent * viewport / Math.Max(1, content)));
        double currentOffset = horizontal ? _offsetX : _offsetY;
        double thumbStart = (horizontal ? track.X : track.Y) +
                            currentOffset / maxOffset * Math.Max(0, trackExtent - thumbExtent);
        Rect thumb = horizontal
            ? new Rect(thumbStart, track.Y, thumbExtent, track.Height)
            : new Rect(track.X, thumbStart, track.Width, thumbExtent);
        return new ScrollMetrics(track, thumb, maxOffset, viewport);
    }

    private bool TryBeginResize(Point point, IPointer pointer)
    {
        if (point.Y <= HeaderHeight)
        {
            for (int index = 0; index < _columnWidths.Count; index++)
            {
                double boundary = CellX(index) + ColumnWidth(index);
                if (Math.Abs(point.X - boundary) <= 4)
                {
                    BeginResize(ResizeAxis.Column, index, point.X, ColumnWidth(index), pointer);
                    return true;
                }
            }
        }
        else if (point.X <= RowHeaderWidth)
        {
            foreach (int index in _visibleRowIndices)
            {
                double boundary = CellY(index) + RowHeight(index);
                if (Math.Abs(point.Y - boundary) <= 4)
                {
                    BeginResize(ResizeAxis.Row, index, point.Y, RowHeight(index), pointer);
                    return true;
                }
            }
        }

        return false;
    }

    private void BeginResize(ResizeAxis axis, int index, double start, double original, IPointer pointer)
    {
        _resizeAxis = axis;
        _resizeIndex = index;
        _resizeStart = start;
        _resizeOriginal = original;
        pointer.Capture(this);
    }

    private SpreadsheetCellPosition? HitTestCell(Point point)
    {
        if (point.X < RowHeaderWidth || point.Y < HeaderHeight ||
            point.X >= Bounds.Width - ScrollbarSize || point.Y >= Bounds.Height - BottomScrollbarSize)
        {
            return null;
        }

        double frozenRight = RowHeaderWidth + FrozenWidth;
        double frozenBottom = HeaderHeight + FrozenHeight;
        double contentX = point.X < frozenRight
            ? point.X - RowHeaderWidth
            : _offsetX + point.X - RowHeaderWidth;
        double contentY = point.Y < frozenBottom
            ? point.Y - HeaderHeight
            : _offsetY + point.Y - HeaderHeight;
        int column = FindIndex(_columnOffsets, contentX);
        int row = FindVisibleRow(contentY);
        if ((point.X >= frozenRight && column < _frozenColumns) ||
            (point.Y >= frozenBottom && row < _frozenRows))
        {
            return null;
        }
        return row >= 0 && row < _rows.Count && column >= 0 && column < _columnWidths.Count
            ? new SpreadsheetCellPosition(row, column)
            : null;
    }

    private Rect? CellRect(SpreadsheetCellPosition position)
    {
        int row = position.Row;
        int column = position.Column;
        if (row < 0 || row >= _rows.Count || column < 0 || column >= _columnWidths.Count ||
            !IsRowVisible(row))
            return null;

        Rect rect = new(CellX(column), CellY(row), ColumnWidth(column), RowHeight(row));
        Rect pane = CellPaneViewport(row, column);
        return IntersectRect(rect, pane);
    }

    private SpreadsheetCellViewModel? GetCell(SpreadsheetCellPosition position)
    {
        int row = position.Row;
        int column = position.Column;
        return row >= 0 && row < _rows.Count && column >= 0 && column < _rows[row].Cells.Count
            ? _rows[row].Cells[column]
            : null;
    }

    private SpreadsheetCellPosition ClampPosition(SpreadsheetCellPosition position)
        => new(
            Math.Clamp(position.Row, 0, Math.Max(0, _rows.Count - 1)),
            Math.Clamp(position.Column, 0, Math.Max(0, _columnWidths.Count - 1)));

    private void EnsureVisible(SpreadsheetCellPosition position)
    {
        int row = position.Row;
        int column = position.Column;
        if (row < 0 || row >= _rows.Count || column < 0 || column >= _columnWidths.Count)
            return;

        double viewportWidth = ScrollViewportWidth;
        double viewportHeight = ScrollViewportHeight;
        double left = _columnOffsets[column];
        double right = _columnOffsets[column + 1];
        double top = _rowOffsets[row];
        double bottom = _rowOffsets[row + 1];

        if (column >= _frozenColumns)
        {
            if (left < FrozenWidth + _offsetX)
                _offsetX = left - FrozenWidth;
            else if (right > FrozenWidth + _offsetX + viewportWidth)
                _offsetX = right - FrozenWidth - viewportWidth;
        }
        if (row >= _frozenRows)
        {
            if (top < FrozenHeight + _offsetY)
                _offsetY = top - FrozenHeight;
            else if (bottom > FrozenHeight + _offsetY + viewportHeight)
                _offsetY = bottom - FrozenHeight - viewportHeight;
        }

        ClampOffsets();
    }

    private void ClampOffsets()
    {
        _offsetX = Math.Clamp(
            _offsetX,
            0,
            Math.Max(0, _columnOffsets[^1] - FrozenWidth - ScrollViewportWidth));
        _offsetY = Math.Clamp(
            _offsetY,
            0,
            Math.Max(0, _rowOffsets[^1] - FrozenHeight - ScrollViewportHeight));
    }

    private void ArrangeOverlays(Size finalSize)
    {
        Rect cell = CellRect(_commands.EditCell) ?? new Rect(0, 0, 0, 0);
        if (_editor.IsVisible && cell.Width > 0 && cell.Height > 0)
        {
            _editor.Measure(cell.Size);
            _editor.Arrange(cell);
        }
        else
            _editor.Arrange(new Rect(0, 0, 0, 0));

        double popupX = Math.Clamp(cell.X, RowHeaderWidth, Math.Max(RowHeaderWidth, finalSize.Width - 340));
        double popupY = Math.Clamp(cell.Bottom + 2, HeaderHeight, Math.Max(HeaderHeight, finalSize.Height - 215));
        _suggestionList.Arrange(new Rect(popupX, popupY, 330, Math.Min(210, _suggestionList.DesiredSize.Height)));
        _signatureBorder.Arrange(new Rect(
            popupX,
            popupY + (_suggestionList.IsVisible ? Math.Min(210, _suggestionList.DesiredSize.Height) + 2 : 0),
            Math.Min(430, Math.Max(100, finalSize.Width - popupX - 10)),
            Math.Min(80, _signatureBorder.DesiredSize.Height)));
    }

    private void BuildGeometry()
    {
        BuildColumnOffsets();
        BuildRowOffsets();
    }

    private void BuildColumnOffsets()
    {
        _columnOffsets.Clear();
        _columnOffsets.Add(0);
        foreach (double width in _columnWidths)
            _columnOffsets.Add(_columnOffsets[^1] + width * _zoomFactor);
        ClampOffsets();
    }

    private void BuildRowOffsets()
    {
        _rowOffsets.Clear();
        _rowOffsets.Add(0);
        _visibleRowIndices.Clear();
        for (int index = 0; index < _rows.Count; index++)
        {
            bool visible = MatchesRowFilter(index);
            if (visible)
                _visibleRowIndices.Add(index);
            _rowOffsets.Add(_rowOffsets[^1] + (visible ? RowHeight(index) : 0));
        }
        ClampOffsets();
    }

    private bool MatchesRowFilter(int rowIndex)
    {
        if (_rowFilterText.Length == 0)
            return true;
        if (rowIndex < 0 || rowIndex >= _rows.Count || _rows[rowIndex].Cells.Count < 2)
            return false;

        SpreadsheetCellViewModel cell = _rows[rowIndex].Cells[1];
        return cell.DisplayValue.Contains(_rowFilterText, StringComparison.CurrentCultureIgnoreCase) ||
               cell.Input.Contains(_rowFilterText, StringComparison.CurrentCultureIgnoreCase);
    }

    private bool IsRowVisible(int rowIndex)
        => rowIndex >= 0 && rowIndex < _rows.Count &&
           (_rowFilterText.Length == 0 || _visibleRowIndices.BinarySearch(rowIndex) >= 0);

    private int FindVisibleRow(double coordinate)
    {
        int low = 0;
        int high = _visibleRowIndices.Count - 1;
        while (low <= high)
        {
            int middle = low + (high - low) / 2;
            int row = _visibleRowIndices[middle];
            if (coordinate < _rowOffsets[row])
                high = middle - 1;
            else if (coordinate >= _rowOffsets[row + 1])
                low = middle + 1;
            else
                return row;
        }

        return -1;
    }

    private double RowHeight(int index)
    {
        double height = _rows[index].Height;
        double baseHeight = double.IsNaN(height) || height <= 0 ? DefaultRowHeight : Math.Max(20, height);
        return baseHeight * _zoomFactor;
    }

    private static int FindIndex(IReadOnlyList<double> offsets, double coordinate)
    {
        if (offsets.Count < 2)
            return 0;

        int low = 0;
        int high = offsets.Count - 2;
        while (low <= high)
        {
            int middle = low + (high - low) / 2;
            if (coordinate < offsets[middle])
                high = middle - 1;
            else if (coordinate >= offsets[middle + 1])
                low = middle + 1;
            else
                return middle;
        }

        return Math.Clamp(low, 0, offsets.Count - 2);
    }

    private void SaveViewportState()
    {
        if (_sheetName.Length == 0)
            return;
        _sheetStates[_sheetName] = new ViewportState(_commands.SelectedCell, _offsetX, _offsetY);
    }

    private void SubscribeRows()
    {
        foreach (SpreadsheetRowViewModel row in _rows)
        {
            _subscribedRows.Add(row);
            row.PropertyChanged += Row_PropertyChanged;
            foreach (SpreadsheetCellViewModel cell in row.Cells)
                cell.PropertyChanged += Cell_PropertyChanged;
        }
    }

    private void UnsubscribeRows()
    {
        foreach (SpreadsheetRowViewModel row in _subscribedRows)
        {
            row.PropertyChanged -= Row_PropertyChanged;
            foreach (SpreadsheetCellViewModel cell in row.Cells)
                cell.PropertyChanged -= Cell_PropertyChanged;
        }
        _subscribedRows.Clear();
    }

    private void Row_PropertyChanged(object? sender, PropertyChangedEventArgs e)
    {
        if (e.PropertyName == nameof(SpreadsheetRowViewModel.Height))
            BuildRowOffsets();
        InvalidateArrange();
        InvalidateVisual();
    }

    private void Cell_PropertyChanged(object? sender, PropertyChangedEventArgs e)
        => InvalidateVisual();

    private static IBrush ParseBrush(string? value, IBrush fallback)
    {
        try
        {
            return string.IsNullOrWhiteSpace(value) ? fallback : Brush.Parse(value);
        }
        catch (FormatException)
        {
            return fallback;
        }
    }

    private sealed record ViewportState(SpreadsheetCellPosition SelectedCell, double OffsetX, double OffsetY);

    private new void InvalidateVisual()
    {
        base.InvalidateVisual();
        _surface.InvalidateVisual();
    }

    private sealed class SpreadsheetSurface(VirtualSpreadsheetViewport owner) : Control
    {
        public override void Render(DrawingContext context)
        {
            base.Render(context);
            owner.RenderSurface(context);
        }
    }

    private enum ResizeAxis
    {
        None,
        Column,
        Row
    }

    private enum ScrollAxis
    {
        None,
        Horizontal,
        Vertical
    }

    private enum SpreadsheetPasteMode
    {
        All,
        Values,
        Formulas,
        Formatting
    }

    private readonly record struct SelectionBounds(int Top, int Left, int Bottom, int Right);

    private readonly record struct ScrollMetrics(
        Rect Track,
        Rect Thumb,
        double MaxOffset,
        double ViewportExtent);

    private sealed record SpreadsheetClipboardCell(
        string Input,
        string Value,
        WorkbookCellFormat Format,
        SpreadsheetCellPosition SourcePosition);

    private sealed record SpreadsheetClipboardPayload(
        string Text,
        IReadOnlyList<IReadOnlyList<SpreadsheetClipboardCell>> Cells);
}

public sealed record VirtualSpreadsheetActiveCellChangedEventArgs(
    SpreadsheetCellViewModel Cell,
    int RowIndex,
    int ColumnIndex,
    string CellReference,
    string Input);

public sealed record VirtualSpreadsheetFormulaReferenceEventArgs(
    string Reference,
    string Formula,
    int CaretIndex);

public sealed record VirtualSpreadsheetColumnExpansionEventArgs(int RequiredColumnCount);

public sealed record VirtualSpreadsheetGridExpansionEventArgs(
    int RequiredRowCount,
    int RequiredColumnCount);

public sealed record VirtualSpreadsheetCellFormatEventArgs(
    SpreadsheetCellViewModel Cell,
    WorkbookCellFormat Format);
