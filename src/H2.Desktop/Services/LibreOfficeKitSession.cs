using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;
using System.Xml;
using H2.Documents;

namespace H2.Desktop.Services;

public sealed class LibreOfficeKitSession : IDisposable
{
    private const int InvalidateTilesCallback = 0;
    private const int DocumentSizeChangedCallback = 13;
    private const int SetPartCallback = 14;
    private const int UnoCommandResultCallback = 16;
    private const int CellCursorCallback = 17;
    private const int CellFormulaCallback = 19;
    private const int CellAddressCallback = 34;
    private const int KeyInputEvent = 0;
    private const int MouseButtonDownEvent = 0;
    private const int MouseButtonUpEvent = 1;
    private const int MouseMoveEvent = 2;

    private readonly object _sync = new();
    private readonly LibreOfficeKitNativeThread _nativeThread;
    private readonly string _sourcePath;
    private readonly string _loadedPath;
    private readonly Action<string>? _diagnostic;
    private readonly Dictionary<string, WorkbookCellEdit> _cellEdits = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, WorkbookCellFormatEdit> _cellFormatEdits = new(StringComparer.OrdinalIgnoreCase);
    private readonly IWorkbookEditor _workbookEditor = new OpenXmlWorkbookReader();
    private readonly IntPtr _office;
    private readonly IntPtr _document;
    private readonly DestroyDelegate _destroyOffice;
    private readonly DestroyDelegate _destroyDocument;
    private readonly FreeDelegate _free;
    private readonly GetPartsDelegate _getParts;
    private readonly GetPartDelegate _getPart;
    private readonly SetPartDelegate _setPart;
    private readonly GetPartNameDelegate _getPartName;
    private readonly PaintTileDelegate _paintTile;
    private readonly GetTileModeDelegate _getTileMode;
    private readonly InitializeForRenderingDelegate _initializeForRendering;
    private readonly RegisterCallbackDelegate _registerCallback;
    private readonly PostKeyEventDelegate _postKeyEvent;
    private readonly PostMouseEventDelegate _postMouseEvent;
    private readonly PostUnoCommandDelegate _postUnoCommand;
    private readonly LibreOfficeKitCallback _callback;
    private string _currentSheetName = string.Empty;
    private string _currentCellReference = string.Empty;
    private string _currentCellInput = string.Empty;
    private volatile bool _userEditActive;
    private volatile bool _documentDirty;
    private volatile bool _disposed;

    private LibreOfficeKitSession(
        LibreOfficeKitRuntime runtime,
        string workbookPath,
        Action<string>? diagnostic,
        LibreOfficeKitNativeThread nativeThread)
    {
        _nativeThread = nativeThread;
        _diagnostic = diagnostic;
        _sourcePath = Path.GetFullPath(workbookPath);
        _loadedPath = CreateLoadPath(_sourcePath, diagnostic);
        diagnostic?.Invoke("Configuring native library search path...");
        if (OperatingSystem.IsWindows())
            SetDllDirectory(runtime.ProgramDirectory);

        // LibreOfficeKit disables language-dependent services when this allowlist is absent.
        // Configure it before the native library is loaded because LibreOffice caches it once.
        string allowlistedLanguages =
            Environment.GetEnvironmentVariable("LOK_ALLOWLIST_LANGUAGES") ?? "vi-VN en-US en";
        SetNativeEnvironmentVariable("LOK_ALLOWLIST_LANGUAGES", allowlistedLanguages);

        diagnostic?.Invoke($"Loading {runtime.NativeLibraryPath}...");
        IntPtr module = NativeLibrary.Load(runtime.NativeLibraryPath);
        IntPtr hookAddress = NativeLibrary.GetExport(module, "libreofficekit_hook_2");
        Hook2Delegate hook = Marshal.GetDelegateForFunctionPointer<Hook2Delegate>(hookAddress);

        string profilePath = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
            "H2.Ver2",
            "LibreOfficeKit",
            "Profiles",
            Environment.ProcessId.ToString());
        InitializeUserProfile(profilePath);
        diagnostic?.Invoke("Initializing LibreOfficeKit office...");
        _office = hook(runtime.ProgramDirectory, ToFileUri(profilePath));
        if (_office == IntPtr.Zero)
            throw new InvalidOperationException("LibreOfficeKit could not initialize its office runtime.");

        diagnostic?.Invoke("LibreOfficeKit office initialized; loading workbook...");
        _destroyOffice = GetFunction<DestroyDelegate>(_office, 1);
        DocumentLoadWithOptionsDelegate load = GetFunction<DocumentLoadWithOptionsDelegate>(_office, 4);
        GetErrorDelegate getError = GetFunction<GetErrorDelegate>(_office, 3);
        _free = GetFunction<FreeDelegate>(_office, 5);

        _document = load(_office, ToFileUri(_loadedPath), "Language=vi-VN");
        if (_document == IntPtr.Zero)
        {
            string error = ReadAndFree(getError(_office));
            _destroyOffice(_office);
            throw new InvalidOperationException(string.IsNullOrWhiteSpace(error)
                ? "LibreOfficeKit could not open the workbook."
                : error);
        }

        _destroyDocument = GetFunction<DestroyDelegate>(_document, 1);
        _getParts = GetFunction<GetPartsDelegate>(_document, 4);
        _getPart = GetFunction<GetPartDelegate>(_document, 6);
        _setPart = GetFunction<SetPartDelegate>(_document, 7);
        _getPartName = GetFunction<GetPartNameDelegate>(_document, 8);
        _paintTile = GetFunction<PaintTileDelegate>(_document, 10);
        _getTileMode = GetFunction<GetTileModeDelegate>(_document, 11);
        _initializeForRendering = GetFunction<InitializeForRenderingDelegate>(_document, 13);
        _registerCallback = GetFunction<RegisterCallbackDelegate>(_document, 14);
        _postKeyEvent = GetFunction<PostKeyEventDelegate>(_document, 15);
        _postMouseEvent = GetFunction<PostMouseEventDelegate>(_document, 16);
        _postUnoCommand = GetFunction<PostUnoCommandDelegate>(_document, 17);

        _callback = HandleCallback;
        int currentPart = _getPart(_document);
        _currentSheetName = ReadAndFree(_getPartName(_document, currentPart));
        _registerCallback(_document, _callback, IntPtr.Zero);
        diagnostic?.Invoke("Workbook loaded; initializing tiled rendering...");
        _initializeForRendering(_document,
            "{\".uno:SpellOnline\":{\"type\":\"boolean\",\"value\":\"false\"}}");
        diagnostic?.Invoke("LibreOfficeKit tiled session ready.");
    }

    public event EventHandler? Invalidated;

    public event EventHandler<string>? CellCursorChanged;

    public event EventHandler<string>? CellAddressChanged;

    public event EventHandler<string>? CellFormulaChanged;

    public event EventHandler? PartChanged;

    public static LibreOfficeKitSession Open(
        LibreOfficeKitRuntime runtime,
        string workbookPath,
        Action<string>? diagnostic = null)
    {
        var nativeThread = new LibreOfficeKitNativeThread();
        try
        {
            return nativeThread.Invoke(() =>
                new LibreOfficeKitSession(
                    runtime,
                    Path.GetFullPath(workbookPath),
                    diagnostic,
                    nativeThread));
        }
        catch
        {
            nativeThread.Dispose();
            throw;
        }
    }

    public IReadOnlyList<string> GetPartNames()
    {
        if (!_nativeThread.IsCurrentThread)
            return _nativeThread.Invoke(GetPartNames);

        lock (_sync)
        {
            ThrowIfDisposed();
            int count = Math.Max(0, _getParts(_document));
            var names = new List<string>(count);
            for (int index = 0; index < count; index++)
                names.Add(ReadAndFree(_getPartName(_document, index)));
            return names;
        }
    }

    public int CurrentPart
    {
        get
        {
            if (!_nativeThread.IsCurrentThread)
                return _nativeThread.Invoke(() => CurrentPart);

            lock (_sync)
            {
                ThrowIfDisposed();
                return _getPart(_document);
            }
        }
    }

    public void SetPart(int index)
    {
        if (!_nativeThread.IsCurrentThread)
        {
            _nativeThread.Invoke(() =>
            {
                SetPart(index);
                return true;
            });
            return;
        }

        lock (_sync)
        {
            ThrowIfDisposed();
            _setPart(_document, index);
            _currentSheetName = ReadAndFree(_getPartName(_document, index));
            _currentCellReference = string.Empty;
            _currentCellInput = string.Empty;
            _userEditActive = false;
        }

        PartChanged?.Invoke(this, EventArgs.Empty);
        Invalidated?.Invoke(this, EventArgs.Empty);
    }

    public (long Width, long Height) GetDocumentSize()
    {
        if (!_nativeThread.IsCurrentThread)
            return _nativeThread.Invoke(GetDocumentSize);

        lock (_sync)
        {
            ThrowIfDisposed();
            if (OperatingSystem.IsWindows())
            {
                GetDocumentSizeWindowsDelegate getSize = GetFunction<GetDocumentSizeWindowsDelegate>(_document, 12);
                getSize(_document, out int width, out int height);
                return (Math.Max(1, width), Math.Max(1, height));
            }

            GetDocumentSizeUnixDelegate getUnixSize = GetFunction<GetDocumentSizeUnixDelegate>(_document, 12);
            getUnixSize(_document, out long unixWidth, out long unixHeight);
            return (Math.Max(1, unixWidth), Math.Max(1, unixHeight));
        }
    }

    public byte[] PaintTile(
        int pixelWidth,
        int pixelHeight,
        int tileX,
        int tileY,
        int tileWidth,
        int tileHeight)
    {
        if (!_nativeThread.IsCurrentThread)
            return _nativeThread.Invoke(() => PaintTile(
                pixelWidth,
                pixelHeight,
                tileX,
                tileY,
                tileWidth,
                tileHeight));

        int stride = checked(pixelWidth * 4);
        byte[] pixels = new byte[checked(stride * pixelHeight)];
        GCHandle handle = GCHandle.Alloc(pixels, GCHandleType.Pinned);
        try
        {
            lock (_sync)
            {
                ThrowIfDisposed();
                _paintTile(
                    _document,
                    handle.AddrOfPinnedObject(),
                    pixelWidth,
                    pixelHeight,
                    tileX,
                    tileY,
                    tileWidth,
                    tileHeight);

                if (_getTileMode(_document) == 0)
                    SwapRedAndBlue(pixels);
            }
        }
        finally
        {
            handle.Free();
        }

        return pixels;
    }

    public void PostText(string text)
    {
        if (!_nativeThread.IsCurrentThread)
        {
            _nativeThread.Invoke(() =>
            {
                PostText(text);
                return true;
            });
            return;
        }

        lock (_sync)
        {
            ThrowIfDisposed();
            _userEditActive = true;
            _documentDirty = true;
            foreach (Rune rune in text.EnumerateRunes())
                _postKeyEvent(_document, KeyInputEvent, rune.Value, 0);
        }
    }

    public void PostKey(int characterCode)
    {
        if (!_nativeThread.IsCurrentThread)
        {
            _nativeThread.Invoke(() =>
            {
                PostKey(characterCode);
                return true;
            });
            return;
        }

        lock (_sync)
        {
            ThrowIfDisposed();
            if (characterCode == 8)
            {
                _userEditActive = true;
                _documentDirty = true;
            }
            _postKeyEvent(_document, KeyInputEvent, characterCode, 0);
        }
    }

    public void PostShortcutKey(int keyCode)
        => PostVirtualKey(keyCode, marksDirty: true);

    public void PostVirtualKey(int keyCode, bool marksDirty = false)
    {
        if (!_nativeThread.IsCurrentThread)
        {
            _nativeThread.Invoke(() =>
            {
                PostVirtualKey(keyCode, marksDirty);
                return true;
            });
            return;
        }

        lock (_sync)
        {
            ThrowIfDisposed();
            if (marksDirty)
            {
                _userEditActive = true;
                _documentDirty = true;
            }
            _postKeyEvent(_document, KeyInputEvent, 0, keyCode);
        }
    }

    public void QueueCurrentCellFormat(
        string? fontName = null,
        double? fontSize = null,
        string? fontColor = null,
        string? fillColor = null,
        string? horizontalAlignment = null,
        bool toggleBold = false,
        bool toggleItalic = false,
        bool toggleUnderline = false,
        bool toggleWrapText = false)
    {
        if (!_nativeThread.IsCurrentThread)
        {
            _nativeThread.Invoke(() =>
            {
                QueueCurrentCellFormat(
                    fontName,
                    fontSize,
                    fontColor,
                    fillColor,
                    horizontalAlignment,
                    toggleBold,
                    toggleItalic,
                    toggleUnderline,
                    toggleWrapText);
                return true;
            });
            return;
        }

        string cellReference = _currentCellReference;
        string sheetName = _currentSheetName;
        if (string.IsNullOrWhiteSpace(cellReference) || string.IsNullOrWhiteSpace(sheetName))
            return;

        string key = CellEditKey(sheetName, cellReference);
        lock (_cellFormatEdits)
        {
            _cellFormatEdits.TryGetValue(key, out WorkbookCellFormatEdit? current);
            current ??= new WorkbookCellFormatEdit(sheetName, cellReference);
            _cellFormatEdits[key] = current with
            {
                FontName = fontName ?? current.FontName,
                FontSize = fontSize ?? current.FontSize,
                FontColor = fontColor ?? current.FontColor,
                FillColor = fillColor ?? current.FillColor,
                HorizontalAlignment = horizontalAlignment ?? current.HorizontalAlignment,
                ToggleBold = current.ToggleBold ^ toggleBold,
                ToggleItalic = current.ToggleItalic ^ toggleItalic,
                ToggleUnderline = current.ToggleUnderline ^ toggleUnderline,
                ToggleWrapText = current.ToggleWrapText ^ toggleWrapText
            };
        }

        _documentDirty = true;
    }

    public void PostMouse(int type, int x, int y, int clickCount, int buttons, int modifiers)
    {
        if (!_nativeThread.IsCurrentThread)
        {
            _nativeThread.Invoke(() =>
            {
                PostMouse(type, x, y, clickCount, buttons, modifiers);
                return true;
            });
            return;
        }

        int eventType = type switch
        {
            0 => MouseButtonDownEvent,
            1 => MouseButtonUpEvent,
            _ => MouseMoveEvent
        };
        lock (_sync)
        {
            ThrowIfDisposed();
            _postMouseEvent(_document, eventType, x, y, clickCount, buttons, modifiers);
        }
    }

    public void PostUnoCommand(string command, string? arguments = null, bool marksDirty = false)
    {
        if (!_nativeThread.IsCurrentThread)
        {
            _nativeThread.Invoke(() =>
            {
                PostUnoCommand(command, arguments, marksDirty);
                return true;
            });
            return;
        }

        lock (_sync)
        {
            ThrowIfDisposed();
            if (string.Equals(command, ".uno:DeleteContents", StringComparison.Ordinal))
            {
                _userEditActive = true;
                marksDirty = true;
            }
            if (marksDirty)
            {
                _documentDirty = true;
            }
            _postUnoCommand(_document, command, arguments, true);
        }
    }

    public void ReplaceCurrentCellInput(string input)
    {
        if (!_nativeThread.IsCurrentThread)
        {
            _nativeThread.Invoke(() =>
            {
                ReplaceCurrentCellInput(input);
                return true;
            });
            return;
        }

        lock (_sync)
        {
            ThrowIfDisposed();
            if (string.IsNullOrWhiteSpace(_currentSheetName) ||
                string.IsNullOrWhiteSpace(_currentCellReference))
            {
                return;
            }

            _postKeyEvent(_document, KeyInputEvent, 27, 0);
            _userEditActive = false;
            _documentDirty = true;
            _currentCellInput = input;
            var edit = new WorkbookCellEdit(_currentSheetName, _currentCellReference, input);
            lock (_cellEdits)
                _cellEdits[CellEditKey(edit.SheetName, edit.CellReference)] = edit;
        }

        CellFormulaChanged?.Invoke(this, input);
    }

    public Task SaveAsync(CancellationToken cancellationToken = default)
    {
        return _nativeThread.InvokeAsync(() =>
        {
            cancellationToken.ThrowIfCancellationRequested();
            List<WorkbookCellEdit> edits;
            lock (_cellEdits)
                edits = _cellEdits.Values.ToList();
            List<WorkbookCellFormatEdit> formatEdits;
            lock (_cellFormatEdits)
                formatEdits = _cellFormatEdits.Values.ToList();

            if (edits.Count == 0 && formatEdits.Count == 0 && !_documentDirty)
                return;

            if (edits.Count > 0)
                _workbookEditor.ApplyCellEdits(_sourcePath, edits);
            if (formatEdits.Count > 0)
                _workbookEditor.ApplyCellFormats(_sourcePath, formatEdits);
            _documentDirty = false;

            lock (_cellEdits)
            {
                foreach (WorkbookCellEdit edit in edits)
                {
                    string key = CellEditKey(edit.SheetName, edit.CellReference);
                    if (_cellEdits.TryGetValue(key, out WorkbookCellEdit? current) && current == edit)
                        _cellEdits.Remove(key);
                }
            }

            lock (_cellFormatEdits)
            {
                foreach (WorkbookCellFormatEdit edit in formatEdits)
                {
                    string key = CellEditKey(edit.SheetName, edit.CellReference);
                    if (_cellFormatEdits.TryGetValue(key, out WorkbookCellFormatEdit? current) && current == edit)
                        _cellFormatEdits.Remove(key);
                }
            }
        }, cancellationToken);
    }

    public bool SaveCopy(string destinationPath)
    {
        if (!_nativeThread.IsCurrentThread)
            return _nativeThread.Invoke(() => SaveCopy(destinationPath));

        SaveAsync().GetAwaiter().GetResult();
        CopyWorkbook(_sourcePath, destinationPath);
        return true;
    }

    public void Dispose()
    {
        if (_disposed)
            return;

        if (!_nativeThread.IsCurrentThread)
        {
            _nativeThread.Invoke(() =>
            {
                Dispose();
                return true;
            });
            _nativeThread.Dispose();
            return;
        }

        lock (_sync)
        {
            if (_disposed)
                return;

            _disposed = true;
            _destroyDocument(_document);
            _destroyOffice(_office);
        }

        if (!string.Equals(_loadedPath, _sourcePath, StringComparison.OrdinalIgnoreCase))
        {
            try
            {
                File.Delete(_loadedPath);
            }
            catch (IOException)
            {
            }
        }
    }

    private void HandleCallback(int type, IntPtr payloadPointer, IntPtr data)
    {
        try
        {
            string payload = Marshal.PtrToStringUTF8(payloadPointer) ?? string.Empty;
            if (type == UnoCommandResultCallback)
                _diagnostic?.Invoke($"LibreOfficeKit command result: {payload}");
            switch (type)
            {
                case InvalidateTilesCallback:
                case DocumentSizeChangedCallback:
                    Invalidated?.Invoke(this, EventArgs.Empty);
                    break;
                case SetPartCallback:
                    PartChanged?.Invoke(this, EventArgs.Empty);
                    Invalidated?.Invoke(this, EventArgs.Empty);
                    break;
                case CellCursorCallback:
                    CellCursorChanged?.Invoke(this, payload);
                    break;
                case CellAddressCallback:
                    SetCurrentCellReference(payload);
                    break;
                case CellFormulaCallback:
                    CellFormulaChanged?.Invoke(this, payload);
                    RecordCellFormula(payload);
                    break;
                case UnoCommandResultCallback:
                    break;
            }
        }
        catch (Exception exception)
        {
            // A managed exception must never cross LibreOfficeKit's native callback boundary.
            _diagnostic?.Invoke($"LibreOfficeKit callback {type} failed: {exception.Message}");
        }
    }

    private void SetCurrentCellReference(string payload)
    {
        string reference = NormalizeCellReference(payload);
        if (!string.IsNullOrEmpty(reference))
            CellAddressChanged?.Invoke(this, reference);
        if (string.Equals(reference, _currentCellReference, StringComparison.OrdinalIgnoreCase))
            return;

        _currentCellReference = reference;
        _userEditActive = false;
    }

    private void RecordCellFormula(string input)
    {
        _currentCellInput = input;
        if (!_userEditActive || string.IsNullOrWhiteSpace(_currentSheetName) ||
            string.IsNullOrWhiteSpace(_currentCellReference))
        {
            return;
        }

        var edit = new WorkbookCellEdit(_currentSheetName, _currentCellReference, input);
        lock (_cellEdits)
            _cellEdits[CellEditKey(edit.SheetName, edit.CellReference)] = edit;
    }

    private static string NormalizeCellReference(string payload)
    {
        Match match = Regex.Match(payload ?? string.Empty, "\\$?([A-Za-z]{1,3})\\$?(\\d+)\\s*$");
        return match.Success
            ? $"{match.Groups[1].Value.ToUpperInvariant()}{match.Groups[2].Value}"
            : string.Empty;
    }

    private static string CellEditKey(string sheetName, string cellReference)
        => $"{sheetName}\u001F{cellReference}";

    private string ReadAndFree(IntPtr value)
    {
        if (value == IntPtr.Zero)
            return string.Empty;

        string result = Marshal.PtrToStringUTF8(value) ?? string.Empty;
        _free(value);
        return result;
    }

    private static string ToFileUri(string path)
        => new Uri(Path.GetFullPath(path)).AbsoluteUri;

    private static void InitializeUserProfile(string profilePath)
    {
        const string registryNamespace = "http://openoffice.org/2001/registry";
        string userDirectory = Path.Combine(profilePath, "user");
        Directory.CreateDirectory(userDirectory);
        string registryPath = Path.Combine(userDirectory, "registrymodifications.xcu");

        using XmlWriter writer = XmlWriter.Create(registryPath, new XmlWriterSettings
        {
            Encoding = new UTF8Encoding(false),
            Indent = true
        });
        writer.WriteStartDocument();
        writer.WriteStartElement("oor", "items", registryNamespace);
        writer.WriteAttributeString("xmlns", "xs", null, "http://www.w3.org/2001/XMLSchema");
        writer.WriteStartElement("item");
        writer.WriteAttributeString(
            "oor",
            "path",
            registryNamespace,
            "/org.openoffice.Office.Jobs/Jobs/org.openoffice.Office.Jobs:Job['UpdateCheck']/Arguments");
        WriteBooleanProfileValue(writer, registryNamespace, "AutoCheckEnabled", false);
        WriteBooleanProfileValue(writer, registryNamespace, "AutoDownloadEnabled", false);
        WriteBooleanProfileValue(writer, registryNamespace, "DownloadSupported", false);
        writer.WriteEndElement();
        writer.WriteEndElement();
        writer.WriteEndDocument();
    }

    private static void WriteBooleanProfileValue(
        XmlWriter writer,
        string registryNamespace,
        string name,
        bool value)
    {
        writer.WriteStartElement("prop");
        writer.WriteAttributeString("oor", "name", registryNamespace, name);
        writer.WriteAttributeString("oor", "op", registryNamespace, "fuse");
        writer.WriteStartElement("value");
        writer.WriteString(XmlConvert.ToString(value));
        writer.WriteEndElement();
        writer.WriteEndElement();
    }

    private static void SetNativeEnvironmentVariable(string name, string value)
    {
        Environment.SetEnvironmentVariable(name, value);
        if (OperatingSystem.IsWindows())
            PutEnvironmentVariable(name, value);
    }

    private static string CreateLoadPath(string sourcePath, Action<string>? diagnostic)
    {
        string extension = Path.GetExtension(sourcePath);

        string shadowFolder = Path.Combine(
            Path.GetTempPath(),
            "H2.Ver2",
            "LibreOfficeKit",
            Environment.ProcessId.ToString(),
            "Documents");
        Directory.CreateDirectory(shadowFolder);
        string shadowPath = Path.Combine(
            shadowFolder,
            $"{Path.GetFileNameWithoutExtension(sourcePath)}-{Guid.NewGuid():N}.xlsx");
        diagnostic?.Invoke($"Creating XLSX shadow for {extension} workbook...");
        CopyWorkbook(sourcePath, shadowPath);
        return shadowPath;
    }

    private static void CopyWorkbook(string sourcePath, string destinationPath)
    {
        string temporaryPath = destinationPath + $".{Guid.NewGuid():N}.tmp";
        try
        {
            using (var source = new FileStream(
                       sourcePath,
                       FileMode.Open,
                       FileAccess.Read,
                       FileShare.ReadWrite | FileShare.Delete))
            using (var destination = new FileStream(
                       temporaryPath,
                       FileMode.CreateNew,
                       FileAccess.Write,
                       FileShare.None))
            {
                source.CopyTo(destination);
            }

            File.Move(temporaryPath, destinationPath, true);
        }
        finally
        {
            try
            {
                File.Delete(temporaryPath);
            }
            catch (IOException)
            {
            }
        }
    }

    private static void SwapRedAndBlue(byte[] pixels)
    {
        for (int index = 0; index < pixels.Length; index += 4)
            (pixels[index], pixels[index + 2]) = (pixels[index + 2], pixels[index]);
    }

    private static T GetFunction<T>(IntPtr instance, int functionIndex)
        where T : Delegate
    {
        IntPtr classPointer = Marshal.ReadIntPtr(instance);
        IntPtr functionPointer = Marshal.ReadIntPtr(classPointer, functionIndex * IntPtr.Size);
        if (functionPointer == IntPtr.Zero)
            throw new MissingMethodException($"LibreOfficeKit function {functionIndex} is unavailable.");
        return Marshal.GetDelegateForFunctionPointer<T>(functionPointer);
    }

    private void ThrowIfDisposed()
        => ObjectDisposedException.ThrowIf(_disposed, this);

    [UnmanagedFunctionPointer(CallingConvention.Cdecl)]
    private delegate IntPtr Hook2Delegate(
        [MarshalAs(UnmanagedType.LPUTF8Str)] string installPath,
        [MarshalAs(UnmanagedType.LPUTF8Str)] string profileUrl);

    [UnmanagedFunctionPointer(CallingConvention.Cdecl)]
    private delegate void DestroyDelegate(IntPtr instance);

    [UnmanagedFunctionPointer(CallingConvention.Cdecl)]
    private delegate IntPtr DocumentLoadWithOptionsDelegate(
        IntPtr office,
        [MarshalAs(UnmanagedType.LPUTF8Str)] string url,
        [MarshalAs(UnmanagedType.LPUTF8Str)] string options);

    [UnmanagedFunctionPointer(CallingConvention.Cdecl)]
    private delegate IntPtr GetErrorDelegate(IntPtr office);

    [UnmanagedFunctionPointer(CallingConvention.Cdecl)]
    private delegate void FreeDelegate(IntPtr value);

    [UnmanagedFunctionPointer(CallingConvention.Cdecl)]
    private delegate int GetPartsDelegate(IntPtr document);

    [UnmanagedFunctionPointer(CallingConvention.Cdecl)]
    private delegate int GetPartDelegate(IntPtr document);

    [UnmanagedFunctionPointer(CallingConvention.Cdecl)]
    private delegate void SetPartDelegate(IntPtr document, int part);

    [UnmanagedFunctionPointer(CallingConvention.Cdecl)]
    private delegate IntPtr GetPartNameDelegate(IntPtr document, int part);

    [UnmanagedFunctionPointer(CallingConvention.Cdecl)]
    private delegate void PaintTileDelegate(
        IntPtr document,
        IntPtr buffer,
        int canvasWidth,
        int canvasHeight,
        int tileX,
        int tileY,
        int tileWidth,
        int tileHeight);

    [UnmanagedFunctionPointer(CallingConvention.Cdecl)]
    private delegate int GetTileModeDelegate(IntPtr document);

    [UnmanagedFunctionPointer(CallingConvention.Cdecl)]
    private delegate void GetDocumentSizeWindowsDelegate(IntPtr document, out int width, out int height);

    [UnmanagedFunctionPointer(CallingConvention.Cdecl)]
    private delegate void GetDocumentSizeUnixDelegate(IntPtr document, out long width, out long height);

    [UnmanagedFunctionPointer(CallingConvention.Cdecl)]
    private delegate void InitializeForRenderingDelegate(
        IntPtr document,
        [MarshalAs(UnmanagedType.LPUTF8Str)] string arguments);

    [UnmanagedFunctionPointer(CallingConvention.Cdecl)]
    private delegate void LibreOfficeKitCallback(int type, IntPtr payload, IntPtr data);

    [UnmanagedFunctionPointer(CallingConvention.Cdecl)]
    private delegate void RegisterCallbackDelegate(
        IntPtr document,
        LibreOfficeKitCallback callback,
        IntPtr data);

    [UnmanagedFunctionPointer(CallingConvention.Cdecl)]
    private delegate void PostKeyEventDelegate(IntPtr document, int type, int characterCode, int keyCode);

    [UnmanagedFunctionPointer(CallingConvention.Cdecl)]
    private delegate void PostMouseEventDelegate(
        IntPtr document,
        int type,
        int x,
        int y,
        int count,
        int buttons,
        int modifiers);

    [UnmanagedFunctionPointer(CallingConvention.Cdecl)]
    private delegate void PostUnoCommandDelegate(
        IntPtr document,
        [MarshalAs(UnmanagedType.LPUTF8Str)] string command,
        [MarshalAs(UnmanagedType.LPUTF8Str)] string? arguments,
        [MarshalAs(UnmanagedType.I1)] bool notifyWhenFinished);

    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool SetDllDirectory(string path);

    [DllImport("ucrtbase.dll", EntryPoint = "_putenv_s", CallingConvention = CallingConvention.Cdecl)]
    private static extern int PutEnvironmentVariable(string name, string value);

}
