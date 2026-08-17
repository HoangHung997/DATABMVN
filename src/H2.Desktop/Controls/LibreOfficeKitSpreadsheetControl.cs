using System;
using System.Collections.Generic;
using System.IO;
using System.Globalization;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text.Json;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;
using Avalonia;
using Avalonia.Controls;
using Avalonia.Input;
using Avalonia.Media;
using Avalonia.Media.Imaging;
using Avalonia.Platform;
using Avalonia.Threading;
using H2.Desktop.Services;

namespace H2.Desktop.Controls;

public sealed class LibreOfficeKitSpreadsheetControl : Control
{
    private const double TwipsPerLogicalPixel = 15;
    private const double SelectionHandleSize = 6;
    private static readonly IBrush SelectionBrush = new SolidColorBrush(Color.Parse("#217346"));
    private readonly object _renderSync = new();
    private CancellationTokenSource? _openCancellation;
    private LibreOfficeKitSession? _session;
    private WriteableBitmap? _bitmap;
    private Rect? _cellCursor;
    private bool _rendering;
    private bool _renderAgain;
    private double _offsetX;
    private double _offsetY;
    private double _zoom = 1;
    private string _currentPartName = string.Empty;
    private string _currentCellReference = string.Empty;
    private string _currentCellInput = string.Empty;
    private int _pointerClickCount = 1;
    private int _pointerButtons = 1;

    public static readonly StyledProperty<string?> WorkbookPathProperty =
        AvaloniaProperty.Register<LibreOfficeKitSpreadsheetControl, string?>(nameof(WorkbookPath));

    public static readonly StyledProperty<string?> PreferredSheetNameProperty =
        AvaloniaProperty.Register<LibreOfficeKitSpreadsheetControl, string?>(nameof(PreferredSheetName));

    static LibreOfficeKitSpreadsheetControl()
    {
        WorkbookPathProperty.Changed.AddClassHandler<LibreOfficeKitSpreadsheetControl>(
            static (control, _) => control.ScheduleOpen());
        PreferredSheetNameProperty.Changed.AddClassHandler<LibreOfficeKitSpreadsheetControl>(
            static (control, _) => control.SelectPreferredPart());
    }

    public LibreOfficeKitSpreadsheetControl()
    {
        Focusable = true;
        ClipToBounds = true;
        InputMethod.SetIsInputMethodEnabled(this, true);
    }

    public string? WorkbookPath
    {
        get => GetValue(WorkbookPathProperty);
        set => SetValue(WorkbookPathProperty, value);
    }

    public string? PreferredSheetName
    {
        get => GetValue(PreferredSheetNameProperty);
        set => SetValue(PreferredSheetNameProperty, value);
    }

    public string CurrentPartName => _currentPartName;

    public event EventHandler<LibreOfficeKitSessionEventArgs>? SessionOpened;

    public event EventHandler<LibreOfficeKitSessionFailedEventArgs>? SessionFailed;

    public event EventHandler<LibreOfficeKitActiveSheetChangedEventArgs>? ActiveSheetChanged;

    public event EventHandler<LibreOfficeKitActiveCellChangedEventArgs>? ActiveCellChanged;

    public override void Render(DrawingContext context)
    {
        base.Render(context);
        context.FillRectangle(Brushes.White, new Rect(Bounds.Size));
        if (_bitmap != null)
        {
            context.DrawImage(
                _bitmap,
                new Rect(_bitmap.Size),
                new Rect(Bounds.Size));
        }

        if (_cellCursor is { } cursor)
        {
            Rect visibleCursor = new(
                Math.Round((cursor.X - _offsetX) * _zoom / TwipsPerLogicalPixel),
                Math.Round((cursor.Y - _offsetY) * _zoom / TwipsPerLogicalPixel),
                Math.Max(1, Math.Round(cursor.Width * _zoom / TwipsPerLogicalPixel)),
                Math.Max(1, Math.Round(cursor.Height * _zoom / TwipsPerLogicalPixel)));
            context.DrawRectangle(null, new Pen(SelectionBrush, 2), visibleCursor);
            context.FillRectangle(
                SelectionBrush,
                new Rect(
                    visibleCursor.Right - SelectionHandleSize / 2,
                    visibleCursor.Bottom - SelectionHandleSize / 2,
                    SelectionHandleSize,
                    SelectionHandleSize));
        }
    }

    public async Task SaveAsync(CancellationToken cancellationToken = default)
    {
        LibreOfficeKitSession? session = _session;
        if (session != null)
            await session.SaveAsync(cancellationToken);
    }

    public void SelectSheet(string? sheetName)
    {
        if (string.IsNullOrWhiteSpace(sheetName) || _session == null)
            return;

        IReadOnlyList<string> names = _session.GetPartNames();
        int index = names.ToList().FindIndex(name =>
            name.Equals(sheetName, StringComparison.OrdinalIgnoreCase));
        if (index < 0)
            return;

        if (index == _session.CurrentPart)
        {
            SetCurrentPartName(names[index]);
            return;
        }

        _session.SetPart(index);
        SetCurrentPartName(names[index]);
        _offsetX = 0;
        _offsetY = 0;
        ScheduleRender();
    }

    public void ReplaceCurrentCellInput(string input)
    {
        if (_session == null)
            return;

        _session.ReplaceCurrentCellInput(input);
        ScheduleRender();
        Focus();
    }

    public void ExecuteUnoCommand(string command, string? arguments = null, bool marksDirty = true)
    {
        if (_session == null || string.IsNullOrWhiteSpace(command))
            return;

        switch (command)
        {
            case ".uno:Bold":
                _session.QueueCurrentCellFormat(toggleBold: true);
                _session.PostShortcutKey(0x2000 | 513);
                break;
            case ".uno:Italic":
                _session.QueueCurrentCellFormat(toggleItalic: true);
                _session.PostShortcutKey(0x2000 | 520);
                break;
            case ".uno:UnderlineSingle":
                _session.QueueCurrentCellFormat(toggleUnderline: true);
                _session.PostShortcutKey(0x2000 | 532);
                break;
            case ".uno:CommonAlignLeft":
                _session.QueueCurrentCellFormat(horizontalAlignment: "left");
                _session.PostUnoCommand(command, arguments);
                break;
            case ".uno:CommonAlignHorizontalCenter":
                _session.QueueCurrentCellFormat(horizontalAlignment: "center");
                _session.PostUnoCommand(command, arguments);
                break;
            case ".uno:CommonAlignRight":
                _session.QueueCurrentCellFormat(horizontalAlignment: "right");
                _session.PostUnoCommand(command, arguments);
                break;
            case ".uno:WrapText":
                _session.QueueCurrentCellFormat(toggleWrapText: true);
                _session.PostUnoCommand(command, arguments);
                break;
            default:
                _session.PostUnoCommand(command, arguments, marksDirty);
                break;
        }
        ScheduleRender();
        Focus();
    }

    public void SetFontFamily(string familyName)
    {
        if (_session == null)
            return;
        _session.QueueCurrentCellFormat(fontName: familyName);
        _session.PostUnoCommand(
            ".uno:CharFontName",
            CreateUnoArgument("CharFontName.FamilyName", "string", familyName));
        ScheduleRender();
        Focus();
    }

    public void SetFontSize(double size)
    {
        if (_session == null)
            return;
        _session.QueueCurrentCellFormat(fontSize: size);
        _session.PostUnoCommand(
            ".uno:FontHeight",
            CreateUnoArguments(
                ("FontHeight.Height", "float", size.ToString(CultureInfo.InvariantCulture)),
                ("FontHeight.Prop", "short", "100"),
                ("FontHeight.Diff", "float", "0")));
        ScheduleRender();
        Focus();
    }

    public void SetFontColor(string hex)
    {
        if (_session == null)
            return;
        _session.QueueCurrentCellFormat(fontColor: hex);
        _session.PostUnoCommand(
            ".uno:Color",
            CreateUnoArgument("Color", "long", ParseRgbColor(hex).ToString(CultureInfo.InvariantCulture)));
        ScheduleRender();
        Focus();
    }

    public void SetCellBackground(string hex)
    {
        if (_session == null)
            return;
        _session.QueueCurrentCellFormat(fillColor: hex);
        _session.PostUnoCommand(
            ".uno:BackgroundColor",
            CreateUnoArgument(
                "BackgroundColor",
                "long",
                ParseRgbColor(hex).ToString(CultureInfo.InvariantCulture)));
        ScheduleRender();
        Focus();
    }

    internal static string CreateUnoArgument(string name, string type, string value)
        => CreateUnoArguments((name, type, value));

    internal static string CreateUnoArguments(params (string Name, string Type, string Value)[] arguments)
        => JsonSerializer.Serialize(arguments.ToDictionary(
            argument => argument.Name,
            argument => (object)new Dictionary<string, string>
            {
                ["type"] = argument.Type,
                ["value"] = argument.Value
            }));

    internal static int ParseRgbColor(string hex)
    {
        string value = (hex ?? string.Empty).Trim().TrimStart('#');
        return value.Length == 6 &&
               int.TryParse(value, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out int color)
            ? color
            : 0;
    }

    protected override void OnAttachedToVisualTree(Avalonia.VisualTreeAttachmentEventArgs e)
    {
        base.OnAttachedToVisualTree(e);
        ScheduleOpen();
    }

    protected override void OnDetachedFromVisualTree(Avalonia.VisualTreeAttachmentEventArgs e)
    {
        _openCancellation?.Cancel();
        ReplaceSession(null);
        _bitmap?.Dispose();
        _bitmap = null;
        base.OnDetachedFromVisualTree(e);
    }

    protected override void OnPropertyChanged(AvaloniaPropertyChangedEventArgs change)
    {
        base.OnPropertyChanged(change);
        if (change.Property == BoundsProperty && Bounds.Width > 0 && Bounds.Height > 0)
            ScheduleRender();
    }

    protected override void OnPointerPressed(PointerPressedEventArgs e)
    {
        base.OnPointerPressed(e);
        if (_session == null)
            return;

        Focus();
        PointerPoint point = e.GetCurrentPoint(this);
        Point documentPoint = ToDocumentPoint(point.Position);
        _pointerButtons = point.Properties.IsRightButtonPressed ? 4 : 1;
        _pointerClickCount = Math.Max(1, e.ClickCount);
        _session.PostMouse(
            0,
            (int)documentPoint.X,
            (int)documentPoint.Y,
            _pointerClickCount,
            _pointerButtons,
            0);
        e.Pointer.Capture(this);
        e.Handled = true;
    }

    protected override void OnPointerMoved(PointerEventArgs e)
    {
        base.OnPointerMoved(e);
        if (_session == null || e.Pointer.Captured != this)
            return;

        PointerPoint point = e.GetCurrentPoint(this);
        Point documentPoint = ToDocumentPoint(point.Position);
        _session.PostMouse(2, (int)documentPoint.X, (int)documentPoint.Y, 1, _pointerButtons, 0);
        e.Handled = true;
    }

    protected override void OnPointerReleased(PointerReleasedEventArgs e)
    {
        base.OnPointerReleased(e);
        if (_session == null)
            return;

        Point documentPoint = ToDocumentPoint(e.GetPosition(this));
        _session.PostMouse(
            1,
            (int)documentPoint.X,
            (int)documentPoint.Y,
            _pointerClickCount,
            _pointerButtons,
            0);
        e.Pointer.Capture(null);
        e.Handled = true;
    }

    protected override void OnPointerWheelChanged(PointerWheelEventArgs e)
    {
        base.OnPointerWheelChanged(e);
        if (_session == null)
            return;

        if (e.KeyModifiers.HasFlag(KeyModifiers.Control))
        {
            double previous = _zoom;
            _zoom = Math.Clamp(_zoom + Math.Sign(e.Delta.Y) * 0.1, 0.5, 2.5);
            Point pointer = e.GetPosition(this);
            _offsetX += pointer.X * TwipsPerLogicalPixel * (1 / previous - 1 / _zoom);
            _offsetY += pointer.Y * TwipsPerLogicalPixel * (1 / previous - 1 / _zoom);
        }
        else if (e.KeyModifiers.HasFlag(KeyModifiers.Shift))
        {
            _offsetX -= e.Delta.Y * 900 / _zoom;
        }
        else
        {
            _offsetY -= e.Delta.Y * 900 / _zoom;
        }

        ClampViewport();
        ScheduleRender();
        e.Handled = true;
    }

    protected override void OnTextInput(TextInputEventArgs e)
    {
        base.OnTextInput(e);
        if (_session == null || string.IsNullOrEmpty(e.Text))
            return;

        _session.PostText(e.Text);
        ScheduleRender();
        e.Handled = true;
    }

    protected override async void OnKeyDown(KeyEventArgs e)
    {
        base.OnKeyDown(e);
        if (_session == null)
            return;

        if (e.KeyModifiers.HasFlag(KeyModifiers.Control) && e.Key == Key.S)
        {
            await SaveAsync();
            e.Handled = true;
            return;
        }

        if (e.KeyModifiers.HasFlag(KeyModifiers.Control) &&
            e.Key is Key.B or Key.I or Key.U)
        {
            string formatCommand = e.Key switch
            {
                Key.B => ".uno:Bold",
                Key.I => ".uno:Italic",
                _ => ".uno:UnderlineSingle"
            };
            ExecuteUnoCommand(formatCommand);
            e.Handled = true;
            return;
        }

        if (!e.KeyModifiers.HasFlag(KeyModifiers.Control) &&
            !e.KeyModifiers.HasFlag(KeyModifiers.Alt) &&
            !string.IsNullOrEmpty(e.KeySymbol) &&
            e.KeySymbol.All(character => !char.IsControl(character)))
        {
            _session.PostText(e.KeySymbol);
            ScheduleRender();
            e.Handled = true;
            return;
        }

        int? virtualKey = e.Key switch
        {
            Key.Left => 1026,
            Key.Right => 1027,
            Key.Up => 1025,
            Key.Down => 1024,
            Key.Home => 1028,
            Key.End => 1029,
            Key.Delete => 1286,
            Key.F2 => 769,
            _ => null
        };
        if (virtualKey.HasValue)
        {
            _session.PostVirtualKey(virtualKey.Value, e.Key == Key.Delete);
            ScheduleRender();
            e.Handled = true;
            return;
        }

        int? characterCode = e.Key switch
        {
            Key.Enter => 13,
            Key.Tab => 9,
            Key.Back => 8,
            Key.Escape => 27,
            _ => null
        };
        if (characterCode.HasValue)
        {
            _session.PostKey(characterCode.Value);
            ScheduleRender();
            e.Handled = true;
        }
    }

    private void ScheduleOpen()
    {
        if (VisualRoot == null)
            return;

        _openCancellation?.Cancel();
        _openCancellation?.Dispose();
        _openCancellation = new CancellationTokenSource();
        _ = OpenWorkbookAsync(_openCancellation.Token);
    }

    private async Task OpenWorkbookAsync(CancellationToken cancellationToken)
    {
        string? path = WorkbookPath;
        if (string.IsNullOrWhiteSpace(path) || !File.Exists(path))
        {
            ReplaceSession(null);
            return;
        }

        // LibreOfficeKit owns process-wide state, so close the previous workbook before opening another.
        ReplaceSession(null);

        LibreOfficeKitRuntime? runtime = LibreOfficeKitRuntimeLocator.TryLocate();
        if (runtime == null)
        {
            SessionFailed?.Invoke(this,
                new LibreOfficeKitSessionFailedEventArgs("LibreOfficeKit runtime was not found."));
            return;
        }
        if (!runtime.IsCompatible)
        {
            SessionFailed?.Invoke(this,
                new LibreOfficeKitSessionFailedEventArgs(runtime.CompatibilityIssue!));
            return;
        }

        try
        {
            LibreOfficeKitSession session = await Task.Run(
                () => LibreOfficeKitSession.Open(runtime, path),
                cancellationToken);
            if (cancellationToken.IsCancellationRequested)
            {
                session.Dispose();
                return;
            }

            ReplaceSession(session);
            SelectPreferredPart();
            IReadOnlyList<string> names = session.GetPartNames();
            int current = Math.Clamp(session.CurrentPart, 0, Math.Max(0, names.Count - 1));
            _currentPartName = names.Count == 0 ? string.Empty : names[current];
            SessionOpened?.Invoke(this,
                new LibreOfficeKitSessionEventArgs(_currentPartName, names));
            ScheduleRender();
        }
        catch (OperationCanceledException)
        {
        }
        catch (Exception ex)
        {
            ReplaceSession(null);
            SessionFailed?.Invoke(this, new LibreOfficeKitSessionFailedEventArgs(ex.Message));
        }
    }

    private void ReplaceSession(LibreOfficeKitSession? session)
    {
        LibreOfficeKitSession? previous = _session;
        if (previous != null)
        {
            previous.Invalidated -= Session_Invalidated;
            previous.CellCursorChanged -= Session_CellCursorChanged;
            previous.PartChanged -= Session_PartChanged;
            previous.CellAddressChanged -= Session_CellAddressChanged;
            previous.CellFormulaChanged -= Session_CellFormulaChanged;
        }

        _session = session;
        if (session != null)
        {
            session.Invalidated += Session_Invalidated;
            session.CellCursorChanged += Session_CellCursorChanged;
            session.PartChanged += Session_PartChanged;
            session.CellAddressChanged += Session_CellAddressChanged;
            session.CellFormulaChanged += Session_CellFormulaChanged;
        }

        previous?.Dispose();
        _offsetX = 0;
        _offsetY = 0;
        _cellCursor = null;
        _currentPartName = string.Empty;
        _currentCellReference = string.Empty;
        _currentCellInput = string.Empty;
    }

    private void SelectPreferredPart()
        => SelectSheet(PreferredSheetName);

    private void Session_Invalidated(object? sender, EventArgs e)
        => Dispatcher.UIThread.Post(ScheduleRender, DispatcherPriority.Background);

    private void Session_PartChanged(object? sender, EventArgs e)
    {
        Dispatcher.UIThread.Post(() =>
        {
            if (_session == null)
                return;
            IReadOnlyList<string> names = _session.GetPartNames();
            int current = _session.CurrentPart;
            if (current >= 0 && current < names.Count)
                SetCurrentPartName(names[current]);
        });
    }

    private void SetCurrentPartName(string sheetName)
    {
        if (string.Equals(_currentPartName, sheetName, StringComparison.OrdinalIgnoreCase))
            return;

        _currentPartName = sheetName;
        ActiveSheetChanged?.Invoke(this, new LibreOfficeKitActiveSheetChangedEventArgs(sheetName));
    }

    private void Session_CellCursorChanged(object? sender, string payload)
    {
        Rect? cursor = ParseRectangle(payload);
        Dispatcher.UIThread.Post(() =>
        {
            _cellCursor = cursor;
            InvalidateVisual();
        });
    }

    private void Session_CellAddressChanged(object? sender, string cellReference)
    {
        Dispatcher.UIThread.Post(() =>
        {
            _currentCellReference = cellReference;
            RaiseActiveCellChanged();
        });
    }

    private void Session_CellFormulaChanged(object? sender, string input)
    {
        Dispatcher.UIThread.Post(() =>
        {
            _currentCellInput = input;
            RaiseActiveCellChanged();
        });
    }

    private void RaiseActiveCellChanged()
        => ActiveCellChanged?.Invoke(
            this,
            new LibreOfficeKitActiveCellChangedEventArgs(_currentCellReference, _currentCellInput));

    private void ScheduleRender()
    {
        if (_session == null || Bounds.Width < 1 || Bounds.Height < 1)
            return;

        lock (_renderSync)
        {
            if (_rendering)
            {
                _renderAgain = true;
                return;
            }
            _rendering = true;
        }

        _ = RenderViewportAsync();
    }

    private async Task RenderViewportAsync()
    {
        try
        {
            LibreOfficeKitSession? session = _session;
            if (session == null)
                return;

            double renderScaling = (VisualRoot as TopLevel)?.RenderScaling ?? 1;
            int pixelWidth = Math.Clamp((int)Math.Ceiling(Bounds.Width * renderScaling), 1, 4096);
            int pixelHeight = Math.Clamp((int)Math.Ceiling(Bounds.Height * renderScaling), 1, 4096);
            int tileWidth = Math.Max(1, (int)Math.Ceiling(Bounds.Width * TwipsPerLogicalPixel / _zoom));
            int tileHeight = Math.Max(1, (int)Math.Ceiling(Bounds.Height * TwipsPerLogicalPixel / _zoom));
            int tileX = Math.Max(0, (int)_offsetX);
            int tileY = Math.Max(0, (int)_offsetY);

            byte[] pixels = await Task.Run(() => session.PaintTile(
                pixelWidth,
                pixelHeight,
                tileX,
                tileY,
                tileWidth,
                tileHeight));
            if (!ReferenceEquals(session, _session))
                return;

            var bitmap = new WriteableBitmap(
                new PixelSize(pixelWidth, pixelHeight),
                new Vector(96 * renderScaling, 96 * renderScaling),
                PixelFormat.Bgra8888,
                AlphaFormat.Premul);
            using (ILockedFramebuffer framebuffer = bitmap.Lock())
            {
                int sourceStride = pixelWidth * 4;
                for (int row = 0; row < pixelHeight; row++)
                {
                    Marshal.Copy(
                        pixels,
                        row * sourceStride,
                        IntPtr.Add(framebuffer.Address, row * framebuffer.RowBytes),
                        sourceStride);
                }
            }

            WriteableBitmap? previous = _bitmap;
            _bitmap = bitmap;
            previous?.Dispose();
            InvalidateVisual();
        }
        catch (ObjectDisposedException)
        {
        }
        catch (Exception ex)
        {
            SessionFailed?.Invoke(this, new LibreOfficeKitSessionFailedEventArgs(ex.Message));
        }
        finally
        {
            bool rerender;
            lock (_renderSync)
            {
                _rendering = false;
                rerender = _renderAgain;
                _renderAgain = false;
            }

            if (rerender)
                ScheduleRender();
        }
    }

    private void ClampViewport()
    {
        if (_session == null)
            return;

        (long width, long height) = _session.GetDocumentSize();
        double visibleWidth = Bounds.Width * TwipsPerLogicalPixel / _zoom;
        double visibleHeight = Bounds.Height * TwipsPerLogicalPixel / _zoom;
        _offsetX = Math.Clamp(_offsetX, 0, Math.Max(0, width - visibleWidth));
        _offsetY = Math.Clamp(_offsetY, 0, Math.Max(0, height - visibleHeight));
    }

    private Point ToDocumentPoint(Point point)
        => new(
            _offsetX + point.X * TwipsPerLogicalPixel / _zoom,
            _offsetY + point.Y * TwipsPerLogicalPixel / _zoom);

    private static Rect? ParseRectangle(string payload)
    {
        string rectangle = payload;
        if (payload.StartsWith('{'))
        {
            try
            {
                using JsonDocument json = JsonDocument.Parse(payload);
                if (json.RootElement.TryGetProperty("rectangle", out JsonElement value))
                    rectangle = value.GetString() ?? string.Empty;
            }
            catch (JsonException)
            {
                return null;
            }
        }

        MatchCollection numbers = Regex.Matches(rectangle, "-?\\d+");
        if (numbers.Count < 4)
            return null;

        return new Rect(
            double.Parse(numbers[0].Value),
            double.Parse(numbers[1].Value),
            double.Parse(numbers[2].Value),
            double.Parse(numbers[3].Value));
    }
}

public sealed record LibreOfficeKitSessionEventArgs(
    string ActiveSheetName,
    IReadOnlyList<string> SheetNames);

public sealed record LibreOfficeKitSessionFailedEventArgs(string Message);

public sealed record LibreOfficeKitActiveSheetChangedEventArgs(string ActiveSheetName);

public sealed record LibreOfficeKitActiveCellChangedEventArgs(
    string CellReference,
    string Input);
