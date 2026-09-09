using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using System.Text.RegularExpressions;
using Avalonia;
using Avalonia.Media;
using ClosedXML.Excel;
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;
using H2.AppServices;
using H2.Core;
using H2.Desktop.Services;
using H2.Documents;
using NeraSpreadSheet.Core;
using NeraSpreadSheet.Editing;
using NeraSpreadSheet.Foundation;

namespace H2.Desktop.ViewModels;

public sealed partial class MainViewModel : ViewModelBase
{
    private readonly OpenXmlWorkbookReader _workbookReader = new();
    private readonly LibreOfficeHeadlessCalculator _headlessCalculator = new();
    private readonly NeraWorkbookSessionHost _neraSessionHost = new();
    private readonly PlatformServiceSet _platformServices;
    private readonly IAppLogger _logger;
    private readonly Dictionary<string, WorkbookTableData> _sheetTableCache =
        new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, SpreadsheetGridState> _sheetGridCache =
        new(StringComparer.OrdinalIgnoreCase);
    private readonly HashSet<string> _failedWordFieldNames = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<(string Sheet, int Row, int Column), string> _pendingCellInputs = new();
    private readonly Dictionary<(string Sheet, int Row, int Column), string> _pendingFormulaCachedValues = new();
    private readonly Dictionary<(string Sheet, int Row, int Column), WorkbookCellFormat> _pendingCellFormats = new();
    private readonly Dictionary<(string Sheet, int Row, int Column), int> _neraStyleIds = new();
    private readonly HashSet<(string Sheet, int Row, int Column)> _calculationFormulaCells = new();
    private readonly HashSet<string> _dirtyLayoutSheets = new(StringComparer.OrdinalIgnoreCase);
    private readonly HashSet<string> _dirtyFreezePaneSheets = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, WorkbookFreezePane> _lastFreezePanes =
        new(StringComparer.OrdinalIgnoreCase);
    private WorkbookSheetData? _activeSheetData;
    private WorkbookTableData? _activeTableData;
    private string? _mainSheetBeforeDocument;
    private string? _documentSheetName;
    private bool _spreadsheetReloadPending;
    private bool _loadingWordSections;
    private bool _loadingWordDocuments;
    private IReadOnlyList<double?> _activeColumnWidths = [];
    private XLWorkbook? _calculationWorkbook;
    private int _nativeBatchEditDepth;
    private bool _nativeBatchChanged;
    private bool _restoringUnsupportedFormulaCache;

    public MainViewModel()
        : this(PlatformServiceFactory.CreateDefault())
    {
    }

    public MainViewModel(PlatformServiceSet platformServices)
    {
        _platformServices = platformServices;
        _logger = _platformServices.Logger;
        _neraSessionHost.CellsChanged += NeraSession_CellsChanged;
        _neraSessionHost.DimensionsChanged += NeraSession_DimensionsChanged;
        _neraSessionHost.ViewChanged += NeraSession_ViewChanged;
        _neraSessionHost.SessionChanged += (_, _) =>
            DocumentSpreadsheetSessionChanged?.Invoke(this, EventArgs.Empty);
        string? calculator = LibreOfficeHeadlessCalculator.FindExecutable();
        _spreadsheetEditorStatus = calculator == null
            ? "NeraSpreadSheet + OpenXML"
            : "NeraSpreadSheet + OpenXML + LibreOffice calculation fallback";
        _selectedFieldColor = FieldColors[0];
        if (_platformServices.OfficeBridge != null)
        {
            _platformServices.OfficeBridge.WorkbookSaveRequested += OfficeBridge_WorkbookSaveRequested;
            SpreadsheetWebUri = _platformServices.OfficeBridge.SpreadsheetUri?.AbsoluteUri ?? "about:blank";
            BridgeStatusMessage = _platformServices.OfficeBridge.StatusDescription;
        }
    }

    [ObservableProperty]
    private string _workbookPath = string.Empty;

    [ObservableProperty]
    private string _windowTitle = "DLDA";

    [ObservableProperty]
    private string _wordPath = string.Empty;

    [ObservableProperty]
    private string _wordFolderPath = string.Empty;

    [ObservableProperty]
    private string _outputPath = string.Empty;

    [ObservableProperty]
    private string? _selectedSheet;

    [ObservableProperty]
    private string _statusMessage = "Ready";

    [ObservableProperty]
    private string _updateSummary = "No document updated yet.";

    [ObservableProperty]
    private bool _isWorkbookDirty;

    [ObservableProperty]
    private bool _hasUnsavedSourceChanges;

    [ObservableProperty]
    private bool _isFreezePaneActive;

    [ObservableProperty]
    private WordDocumentOption? _selectedWordDocument;

    [ObservableProperty]
    private WordFieldColorOption? _selectedFieldColor;

    [ObservableProperty]
    private WordFieldRowViewModel? _selectedWordField;

    [ObservableProperty]
    private WordSectionOption? _selectedWordSection;

    [ObservableProperty]
    private bool _isAlwaysOnTop;

    [ObservableProperty]
    private bool _isUpdating;

    [ObservableProperty]
    private bool _isSavingWorkbook;

    [ObservableProperty]
    private double _updateProgress;

    [ObservableProperty]
    private string _updateProgressText = string.Empty;

    [ObservableProperty]
    private int _selectedTabIndex;

    [ObservableProperty]
    private string _spreadsheetWebUri = "about:blank";

    [ObservableProperty]
    private string _bridgeStatusMessage = "Office bridge is not running.";

    [ObservableProperty]
    private string _spreadsheetEditorStatus = string.Empty;

    public ObservableCollection<string> SheetNames { get; } = [];

    public ObservableCollection<SheetButtonViewModel> SheetButtons { get; } = [];

    public ObservableCollection<SheetButtonViewModel> DocumentSheetButtons { get; } = [];

    public ObservableCollection<string> RecentFiles { get; } = [];

    private ObservableCollection<string> _sheetColumnHeaders = [];
    public ObservableCollection<string> SheetColumnHeaders
    {
        get => _sheetColumnHeaders;
        private set => SetProperty(ref _sheetColumnHeaders, value);
    }

    private ObservableCollection<SpreadsheetRowViewModel> _spreadsheetRows = [];
    public ObservableCollection<SpreadsheetRowViewModel> SpreadsheetRows
    {
        get => _spreadsheetRows;
        private set => SetProperty(ref _spreadsheetRows, value);
    }

    private ObservableCollection<SpreadsheetRowViewModel> _documentSpreadsheetRows = [];
    public ObservableCollection<SpreadsheetRowViewModel> DocumentSpreadsheetRows
    {
        get => _documentSpreadsheetRows;
        private set => SetProperty(ref _documentSpreadsheetRows, value);
    }

    public ObservableCollection<WordFieldRowViewModel> WordFields { get; } = [];

    public ObservableCollection<WordDocumentOption> WordDocuments { get; } = [];

    public ObservableCollection<WordSectionOption> WordSections { get; } = [];

    public SpreadsheetSession? DocumentSpreadsheetSession => _neraSessionHost.Session;

    public bool IsMainTabSelected => SelectedTabIndex == 0;

    public bool IsDocumentTabSelected => SelectedTabIndex == 1;

    public bool IsFieldListTabSelected => SelectedTabIndex == 2;

    public IReadOnlyList<WordFieldColorOption> FieldColors { get; } =
    [
        new("Den", "#000000"),
        new("Do", "#C00000"),
        new("Xanh duong", "#1565C0"),
        new("Xanh la", "#16803A"),
        new("Tim", "#7E22CE"),
        new("Cam", "#C2410C"),
        new("Xam", "#64748B")
    ];

    public IReadOnlyList<string> SpreadsheetFontFamilies { get; } =
    [
        "Arial",
        "Calibri",
        "Cambria",
        "Times New Roman",
        "Tahoma",
        "Verdana",
        "Liberation Sans",
        "Liberation Serif"
    ];

    public IReadOnlyList<double> SpreadsheetFontSizes { get; } =
    [8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 32];

    public IReadOnlyList<WordFieldColorOption> SpreadsheetTextColors { get; } =
    [
        new("Den", "#000000"),
        new("Do", "#C00000"),
        new("Xanh duong", "#1565C0"),
        new("Xanh la", "#16803A"),
        new("Tim", "#7E22CE"),
        new("Cam", "#C2410C"),
        new("Trang", "#FFFFFF")
    ];

    public IReadOnlyList<WordFieldColorOption> SpreadsheetFillColors { get; } =
    [
        new("Khong mau", "#FFFFFF"),
        new("Vang", "#FFF2CC"),
        new("Xanh nhat", "#DDEBF7"),
        new("Xanh la nhat", "#E2F0D9"),
        new("Do nhat", "#FCE4D6"),
        new("Xam", "#E7E6E6")
    ];

    public IReadOnlyList<WordFieldColorOption> SpreadsheetThemeColors { get; } =
    [
        new("Trang", "#FFFFFF"), new("Den", "#000000"), new("Xam nhat", "#E7E6E6"), new("Xanh xam dam", "#44546A"), new("Xanh Accent 1", "#5B9BD5"), new("Cam Accent 2", "#ED7D31"), new("Xam Accent 3", "#A5A5A5"), new("Vang Accent 4", "#FFC000"), new("Xanh Accent 5", "#4472C4"), new("Xanh la Accent 6", "#70AD47"),
        new("Trang 95%", "#F2F2F2"), new("Den 50%", "#7F7F7F"), new("Xam 15%", "#D0CECE"), new("Xanh xam 80%", "#D6DCE4"), new("Xanh 80%", "#DEEBF7"), new("Cam 80%", "#FCE4D6"), new("Xam 80%", "#EDEDED"), new("Vang 80%", "#FFF2CC"), new("Xanh dam 80%", "#D9E2F3"), new("Xanh la 80%", "#E2F0D9"),
        new("Trang 85%", "#D9D9D9"), new("Den 65%", "#595959"), new("Xam 35%", "#AEAAAA"), new("Xanh xam 60%", "#ADB9CA"), new("Xanh 60%", "#BDD7EE"), new("Cam 60%", "#F8CBAD"), new("Xam 60%", "#DBDBDB"), new("Vang 60%", "#FFE699"), new("Xanh dam 60%", "#B4C6E7"), new("Xanh la 60%", "#C6E0B4"),
        new("Trang 75%", "#BFBFBF"), new("Den 75%", "#404040"), new("Xam 55%", "#757171"), new("Xanh xam 40%", "#8497B0"), new("Xanh 40%", "#9DC3E6"), new("Cam 40%", "#F4B084"), new("Xam 40%", "#C9C9C9"), new("Vang 40%", "#FFD966"), new("Xanh dam 40%", "#8EA9DB"), new("Xanh la 40%", "#A9D18E"),
        new("Trang 65%", "#A6A6A6"), new("Den 85%", "#262626"), new("Xam dam", "#3B3838"), new("Xanh xam toi", "#323F4F"), new("Xanh toi", "#2E75B6"), new("Cam toi", "#C65911"), new("Xam toi", "#7B7B7B"), new("Vang toi", "#BF9000"), new("Xanh dam toi", "#2F5597"), new("Xanh la toi", "#548235"),
        new("Trang 50%", "#7F7F7F"), new("Den 95%", "#0D0D0D"), new("Xam rat dam", "#161616"), new("Xanh xam rat dam", "#222A35"), new("Xanh rat dam", "#1F4E78"), new("Cam rat dam", "#833C0C"), new("Xam rat toi", "#525252"), new("Vang rat dam", "#7F6000"), new("Xanh dam rat toi", "#203864"), new("Xanh la rat toi", "#375623")
    ];

    public IReadOnlyList<WordFieldColorOption> SpreadsheetStandardColors { get; } =
    [
        new("Do dam", "#C00000"), new("Do", "#FF0000"), new("Cam", "#FFC000"), new("Vang", "#FFFF00"), new("Xanh la nhat", "#92D050"),
        new("Xanh la", "#00B050"), new("Xanh cyan", "#00B0F0"), new("Xanh duong", "#0070C0"), new("Xanh navy", "#002060"), new("Tim", "#7030A0")
    ];

    public ObservableCollection<WordFieldColorOption> SpreadsheetRecentColors { get; } = [];

    public event EventHandler? SheetGridChanged;

    public event EventHandler? SpreadsheetWorkbookPublished;

    public event EventHandler? DocumentSpreadsheetSessionChanged;

    public void LoadStartupFiles(IEnumerable<string> paths)
    {
        string[] startupPaths = paths.Where(path => !string.IsNullOrWhiteSpace(path)).ToArray();
        bool loadedAny = false;

        foreach (string path in startupPaths)
        {
            switch (LaunchFileClassifier.Classify(path))
            {
                case LaunchFileKind.Workbook:
                    LoadWorkbook(path);
                    loadedAny = true;
                    break;

                case LaunchFileKind.WordDocument:
                    LoadWordDocument(path);
                    loadedAny = true;
                    break;
            }
        }

        if (!loadedAny && startupPaths.Length > 0)
            StatusMessage = "No supported startup file found.";
    }

    public void LoadWorkbook(string path)
    {
        try
        {
            string fullPath = ResolveExistingFile(path);
            byte[] workbookBytes = File.ReadAllBytes(fullPath);
            IReadOnlyList<WorkbookTableData> tables;
            using (var workbookStream = new MemoryStream(workbookBytes, writable: false))
                tables = _workbookReader.ReadTables(workbookStream);

            CloseInMemoryWorkbook();
            _sheetTableCache.Clear();
            _sheetGridCache.Clear();
            _pendingCellInputs.Clear();
            _pendingFormulaCachedValues.Clear();
            _pendingCellFormats.Clear();
            _neraStyleIds.Clear();
            _dirtyLayoutSheets.Clear();
            _dirtyFreezePaneSheets.Clear();
            _lastFreezePanes.Clear();
            _nativeBatchEditDepth = 0;
            _nativeBatchChanged = false;
            IsWorkbookDirty = false;
            HasUnsavedSourceChanges = false;
            _documentSheetName = null;
            WorkbookPath = fullPath;
            foreach (WorkbookTableData table in tables)
                _sheetTableCache[table.Name] = table;
            if (!OpenDocumentSpreadsheetSession(workbookBytes))
                OpenCalculationWorkbook(tables);
            AddRecent(fullPath);

            RefreshWorkbookSheetList(tables.Select(table => table.Name), preserveSelected: false);
            if (_activeTableData != null)
                PublishWorkbookToBridge(_activeTableData);
            RefreshWordDocuments(Path.GetDirectoryName(fullPath));
            PublishBridgeContext();
            StatusMessage = SheetNames.Count == 0
                ? "Workbook has no sheets."
                : $"Loaded workbook: {Path.GetFileName(path)}";
        }
        catch (Exception ex)
        {
            _logger.Error($"Could not load workbook '{path}'.", ex);
            StatusMessage = $"Workbook error: {ex.Message}";
        }
    }

    public void LoadWordDocument(string path)
    {
        try
        {
            string fullPath = ResolveExistingFile(path);
            EnsureWordDocumentSupported(fullPath);
            WordPath = fullPath;
            AddRecent(fullPath);
            SelectWordDocument(fullPath);
            OpenOrActivateWordDocument(fullPath);
            _failedWordFieldNames.Clear();
            WordFields.Clear();
            SelectedWordField = null;
            WordSections.Clear();
            SelectedWordSection = null;
            PublishBridgeContext();
            StatusMessage = $"Linked Word document: {Path.GetFileName(path)}";
            _ = RefreshWordSectionsAsync();
        }
        catch (Exception ex)
        {
            _logger.Error($"Could not load Word document '{path}'.", ex);
            StatusMessage = $"Word document error: {ex.Message}";
        }
    }

    public void LoadWordFolder(string path)
    {
        try
        {
            if (string.IsNullOrWhiteSpace(path))
                throw new ArgumentException("Folder path is required.", nameof(path));

            string fullPath = Path.GetFullPath(path);
            if (!Directory.Exists(fullPath))
                throw new DirectoryNotFoundException($"Folder was not found: {fullPath}");

            WordFolderPath = fullPath;
            RefreshWordDocuments(fullPath);

            if (WordDocuments.Count == 0)
            {
                WordPath = string.Empty;
                SelectedWordDocument = null;
                WordSections.Clear();
                SelectedWordSection = null;
                PublishBridgeContext();
                StatusMessage = $"No Word documents found in: {fullPath}";
                return;
            }

            if (SelectedWordDocument != null &&
                !string.Equals(SelectedWordDocument.FullPath, WordPath, StringComparison.OrdinalIgnoreCase))
            {
                LoadWordDocument(SelectedWordDocument.FullPath);
            }

            StatusMessage = $"Loaded {WordDocuments.Count} Word document(s) from: {fullPath}";
        }
        catch (Exception ex)
        {
            _logger.Error($"Could not load Word folder '{path}'.", ex);
            StatusMessage = $"Word folder error: {ex.Message}";
        }
    }

    public void SetOutputPath(string path)
    {
        OutputPath = path;
        PublishBridgeContext();
        StatusMessage = $"Output selected: {Path.GetFileName(path)}";
    }

    [RelayCommand]
    private void OpenWorkbookInSpreadsheetApp()
    {
        string activeWorkbookPath = ActiveWorkbookPath;
        try
        {
            if (string.IsNullOrWhiteSpace(activeWorkbookPath) || !File.Exists(activeWorkbookPath))
            {
                StatusMessage = "Select a workbook first.";
                return;
            }

            if (IsWorkbookDirty)
            {
                SaveWorkbook();
                if (IsWorkbookDirty)
                    return;
            }

            Process.Start(new ProcessStartInfo(activeWorkbookPath)
            {
                UseShellExecute = true
            });

            StatusMessage = $"Opened workbook in spreadsheet app: {Path.GetFileName(activeWorkbookPath)}";
        }
        catch (Exception ex)
        {
            _logger.Error("Could not open workbook in spreadsheet app.", ex);
            StatusMessage = $"Open spreadsheet error: {ex.Message}";
        }
    }

    [RelayCommand]
    private void ReloadWorkbook()
    {
        if (string.IsNullOrWhiteSpace(WorkbookPath) || string.IsNullOrWhiteSpace(SelectedSheet))
        {
            StatusMessage = "Select a workbook sheet first.";
            return;
        }

        string workbookPath = WorkbookPath;
        string selectedSheet = SelectedSheet;

        if (IsWorkbookDirty)
        {
            SaveWorkbook();
            if (IsWorkbookDirty)
                return;
        }

        LoadWorkbook(workbookPath);
        string? restoredSheet = SheetNames.FirstOrDefault(name =>
            name.Equals(selectedSheet, StringComparison.OrdinalIgnoreCase));
        if (!string.IsNullOrWhiteSpace(restoredSheet) &&
            !string.Equals(SelectedSheet, restoredSheet, StringComparison.OrdinalIgnoreCase))
        {
            SelectedSheet = restoredSheet;
        }
    }

    [RelayCommand]
    private void SaveWorkbook()
    {
        if (IsSavingWorkbook)
            return;

        try
        {
            WorkbookSaveBatch batch = CreateWorkbookSaveBatch();
            WriteWorkbookSaveBatch(batch);
            CompleteWorkbookSave(batch);
        }
        catch (Exception ex)
        {
            _logger.Error("Could not save workbook.", ex);
            StatusMessage = $"Save error: {ex.Message}";
        }
    }

    [RelayCommand(CanExecute = nameof(CanSaveWorkbookToSource))]
    private void SaveWorkbookToSource()
    {
        if (!CanSaveWorkbookToSource())
        {
            StatusMessage = "No source workbook is available.";
            return;
        }

        SaveWorkbook();
    }

    private bool CanSaveWorkbookToSource()
        => !string.IsNullOrWhiteSpace(WorkbookPath) && File.Exists(WorkbookPath);


    public async Task<WorkbookRecalculationResult?> RecalculateWorkbookAsync()
    {
        if (string.IsNullOrWhiteSpace(ActiveWorkbookPath) || !File.Exists(ActiveWorkbookPath))
            return null;

        SpreadsheetEditorStatus = "NeraSpreadSheet + OpenXML - calculating formulas...";
        WorkbookRecalculationResult result = await _headlessCalculator.RecalculateAsync(ActiveWorkbookPath);
        if (result.Success)
        {
            int changedCells = RefreshRecalculatedValuesInPlace();
            OpenDocumentSpreadsheetSession(File.ReadAllBytes(ActiveWorkbookPath));
            SpreadsheetEditorStatus = result.Message.Contains("built-in", StringComparison.OrdinalIgnoreCase)
                ? "NeraSpreadSheet + OpenXML"
                : "NeraSpreadSheet + OpenXML + LibreOffice calculation fallback";
            StatusMessage = changedCells > 0
                ? $"{result.Message} Updated {changedCells} changed cell(s)."
                : result.Message;
            RefreshWindowTitle();
            PublishBridgeContext();
        }
        else
        {
            SpreadsheetEditorStatus = result.RuntimeAvailable
                ? "NeraSpreadSheet + OpenXML - calculation failed"
                : "NeraSpreadSheet + OpenXML - external formula calculation";
            StatusMessage = result.Message;
        }

        return result;
    }

    private bool CanUpdateDocument()
        => !IsUpdating;

    [RelayCommand(CanExecute = nameof(CanUpdateDocument))]
    private async Task UpdateDocumentAsync()
    {
        if (IsUpdating)
            return;

        try
        {
            IsUpdating = true;
            SetUpdateProgress(2, "Chuan bi");
            if (string.IsNullOrWhiteSpace(WordPath) || !File.Exists(WordPath))
            {
                StatusMessage = "Select a Word document first.";
                return;
            }

            if (_activeSheetData == null)
            {
                StatusMessage = "Select a workbook sheet first.";
                return;
            }

            SetUpdateProgress(10, "Kiem tra du lieu");
            SetUpdateProgress(20, "Mo lien ket Word");
            var fieldProgress = new Progress<WordUpdateProgress>(value =>
            {
                double ratio = value.TotalFields <= 0
                    ? 0
                    : Math.Clamp((double)value.ProcessedFields / value.TotalFields, 0, 1);
                SetUpdateProgress(25 + ratio * 65,
                    value.TotalFields <= 0
                        ? "Dang cap nhat field"
                        : $"Field {Math.Min(value.ProcessedFields, value.TotalFields)}/{value.TotalFields}");
            });

            if (_platformServices.WordIntegration is IWordDocumentLinker linker && linker.SupportsLinkedDocuments)
            {
                string wordPath = WordPath;
                FieldValueMap fieldValues = _activeSheetData.FieldValues;
                DocumentUpdateResult linkedResult = await RunWordOperationAsync(() =>
                {
                    DocumentUpdateResult updateResult = linker is IProgressWordDocumentLinker progressLinker
                        ? progressLinker.UpdateLinkedDocument(wordPath, fieldValues, fieldProgress)
                        : linker.UpdateLinkedDocument(wordPath, fieldValues);
                    if (_platformServices.WordIntegration is IWordFieldColorizer colorizer &&
                        colorizer.SupportsFieldColoring &&
                        SelectedFieldColor != null)
                    {
                        colorizer.ApplyFieldColor(wordPath, SelectedFieldColor.Hex);
                    }

                    return updateResult;
                });
                SetUpdateProgress(96, "Tong hop ket qua");
                CaptureWordUpdateFailures(linkedResult);
                UpdateSummary = $"{linkedResult.UpdatedFields}/{linkedResult.TotalFields} fields updated in linked Word. {linkedResult.FailedFields} need review.";
                StatusMessage = $"Updated linked Word: {Path.GetFileName(WordPath)}";
                SetUpdateProgress(100, "Hoan thanh");
                return;
            }

            string destination = string.IsNullOrWhiteSpace(OutputPath)
                ? BuildDefaultOutputPath(WordPath)
                : OutputPath;

            if (PathsAreSame(destination, WordPath))
                destination = BuildDefaultOutputPath(WordPath);

            string sourcePath = WordPath;
            FieldValueMap values = _activeSheetData.FieldValues;
            DocumentUpdateResult result = await RunWordOperationAsync(() =>
                _platformServices.WordIntegration.UpdateDocument(sourcePath, destination, values));
            SetUpdateProgress(96, "Tong hop ket qua");
            CaptureWordUpdateFailures(result);
            OutputPath = destination;
            UpdateSummary = $"{result.UpdatedFields}/{result.TotalFields} fields updated. {result.FailedFields} need review.";
            StatusMessage = $"Updated: {Path.GetFileName(destination)}";
            SetUpdateProgress(100, "Hoan thanh");
        }
        catch (Exception ex)
        {
            _logger.Error("Could not update document.", ex);
            StatusMessage = $"Update error: {ex.Message}";
            UpdateProgressText = "Loi cap nhat";
        }
        finally
        {
            if (UpdateProgress >= 100)
                await Task.Delay(350);
            IsUpdating = false;
        }
    }

    public IReadOnlyList<FieldNameMapping> BuildInitialFieldMappings()
    {
        List<FieldNameMapping> mappings =
        [
            new("GOITHAU_TENDUAN", "TENDUAN"),
            new("GOITHAU_DIADIEM", "DIADIEM")
        ];
        HashSet<string> oldFields = mappings
            .Select(mapping => mapping.OldField)
            .ToHashSet(StringComparer.OrdinalIgnoreCase);

        try
        {
            if (!string.IsNullOrWhiteSpace(WordPath) &&
                File.Exists(WordPath) &&
                _platformServices.WordIntegration is IWordFieldReader reader &&
                reader.CanReadDocument(WordPath))
            {
                foreach (MergeField field in reader.ReadFields(WordPath))
                {
                    string name = field.Name.Trim();
                    if (name.StartsWith("TC_", StringComparison.OrdinalIgnoreCase) &&
                        name.Length > 3 &&
                        oldFields.Add(name))
                    {
                        mappings.Add(new FieldNameMapping(name, name.Substring(3)));
                    }
                }
            }
        }
        catch (Exception ex)
        {
            _logger.Warning($"Could not inspect Word fields for UpdateVerNew defaults: {ex.Message}");
        }

        return mappings;
    }

    public void UpdateVerNew(IReadOnlyList<FieldNameMapping> mappings)
    {
        try
        {
            if (string.IsNullOrWhiteSpace(WordPath) || !File.Exists(WordPath))
            {
                StatusMessage = "Select a Word document first.";
                return;
            }

            if (_platformServices.WordIntegration is not IWordFieldMaintenance maintenance ||
                !maintenance.SupportsFieldMaintenance)
            {
                StatusMessage = "UpdateVerNew is not supported by the current Word connection.";
                return;
            }

            int changed = maintenance.MigrateLegacyFieldNames(WordPath, mappings);
            StatusMessage = $"UpdateVerNew changed {changed} legacy field name(s).";
        }
        catch (Exception ex)
        {
            _logger.Error("Could not migrate legacy Word fields.", ex);
            StatusMessage = $"UpdateVerNew error: {ex.Message}";
        }
    }

    [RelayCommand]
    private void ToggleFieldCodes()
    {
        try
        {
            if (string.IsNullOrWhiteSpace(WordPath) || !File.Exists(WordPath))
            {
                StatusMessage = "Select a Word document first.";
                return;
            }

            if (_platformServices.WordIntegration is not IWordFieldMaintenance maintenance ||
                !maintenance.SupportsFieldMaintenance)
            {
                StatusMessage = "Show/Hide is not supported by the current Word connection.";
                return;
            }

            maintenance.ToggleFieldCodes(WordPath);
            StatusMessage = "Toggled Word field codes/results.";
        }
        catch (Exception ex)
        {
            _logger.Error("Could not toggle Word field codes.", ex);
            StatusMessage = $"Show/Hide error: {ex.Message}";
        }
    }

    partial void OnSelectedSheetChanged(string? value)
    {
        if (string.IsNullOrWhiteSpace(value) || string.IsNullOrWhiteSpace(ActiveWorkbookPath))
            return;

        LoadSheet(value);
        UpdateSheetButtonSelection();
        PublishBridgeContext();
    }

    partial void OnWorkbookPathChanged(string value)
        => RefreshWindowTitle();

    partial void OnHasUnsavedSourceChangesChanged(bool value)
        => SaveWorkbookToSourceCommand.NotifyCanExecuteChanged();

    partial void OnSelectedWordDocumentChanged(WordDocumentOption? value)
    {
        if (_loadingWordDocuments || value == null ||
            string.Equals(value.FullPath, WordPath, StringComparison.OrdinalIgnoreCase))
            return;

        LoadWordDocument(value.FullPath);
    }

    partial void OnSelectedWordSectionChanged(WordSectionOption? value)
    {
        if (!_loadingWordSections && value != null)
            _ = NavigateToWordSectionAsync(value);
    }

    partial void OnSelectedTabIndexChanged(int value)
    {
        OnPropertyChanged(nameof(IsMainTabSelected));
        OnPropertyChanged(nameof(IsDocumentTabSelected));
        OnPropertyChanged(nameof(IsFieldListTabSelected));
    }

    partial void OnIsUpdatingChanged(bool value)
        => UpdateDocumentCommand.NotifyCanExecuteChanged();

    partial void OnSelectedFieldColorChanged(WordFieldColorOption? value)
    {
        if (value != null && !string.IsNullOrWhiteSpace(WordPath))
            ApplySelectedFieldColor(updateStatus: true);
    }

    public void SelectSheet(string? sheetName)
    {
        if (string.IsNullOrWhiteSpace(sheetName))
            return;

        if (string.Equals(SelectedSheet, sheetName, StringComparison.OrdinalIgnoreCase))
            return;

        SelectedSheet = sheetName;
    }

    private string ActiveWorkbookPath
        => WorkbookPath;

    private string ResolveActiveWorkbookSavePath(string? bridgePath)
    {
        if (!string.IsNullOrWhiteSpace(bridgePath) &&
            !string.IsNullOrWhiteSpace(ActiveWorkbookPath) &&
            (string.Equals(bridgePath, ActiveWorkbookPath, StringComparison.OrdinalIgnoreCase) ||
             string.Equals(bridgePath, WorkbookPath, StringComparison.OrdinalIgnoreCase)))
        {
            return ActiveWorkbookPath;
        }

        return !string.IsNullOrWhiteSpace(ActiveWorkbookPath)
            ? ActiveWorkbookPath
            : bridgePath ?? string.Empty;
    }

    public void SelectAndActivateWordDocument(WordDocumentOption? document)
    {
        if (document == null)
            return;

        if (string.Equals(document.FullPath, WordPath, StringComparison.OrdinalIgnoreCase))
        {
            OpenOrActivateWordDocument(document.FullPath);
            StatusMessage = $"Linked Word document: {document.Name}";
            return;
        }

        LoadWordDocument(document.FullPath);
    }

    public void SetDocumentEditorActiveSheet(string? sheetName)
    {
        RememberDocumentSheet(sheetName);
        string? active = PreferredDocumentSheet;
        _neraSessionHost.ActivateWorksheet(active);
        SpreadsheetEditorStatus = string.IsNullOrWhiteSpace(active)
            ? "NeraSpreadSheet + OpenXML"
            : $"NeraSpreadSheet + OpenXML - {active}";
    }

    public string? AddDocumentWorksheet()
    {
        if (string.IsNullOrWhiteSpace(ActiveWorkbookPath) || !File.Exists(ActiveWorkbookPath))
            return null;

        if (IsWorkbookDirty)
        {
            SaveWorkbook();
            if (IsWorkbookDirty)
                return null;
        }

        try
        {
            string created = _workbookReader.AddWorksheet(ActiveWorkbookPath);
            OpenDocumentSpreadsheetSession(File.ReadAllBytes(ActiveWorkbookPath));
            RefreshWorkbookSheetList(preserveSelected: true);
            _documentSheetName = created;
            SelectedSheet = created;
            UpdateDocumentSheetButtonSelection();
            OnPropertyChanged(nameof(PreferredDocumentSheet));
            SpreadsheetEditorStatus = $"NeraSpreadSheet + OpenXML - {created}";
            RefreshWindowTitle();
            StatusMessage = $"Added worksheet: {created}";
            return created;
        }
        catch (Exception ex)
        {
            _logger.Error("Could not add worksheet.", ex);
            StatusMessage = $"Add worksheet error: {ex.Message}";
            return null;
        }
    }

    public void RememberSpreadsheetColor(WordFieldColorOption color)
    {
        WordFieldColorOption? existing = SpreadsheetRecentColors.FirstOrDefault(item =>
            item.Hex.Equals(color.Hex, StringComparison.OrdinalIgnoreCase));
        if (existing != null)
            SpreadsheetRecentColors.Remove(existing);
        SpreadsheetRecentColors.Insert(0, color);
        while (SpreadsheetRecentColors.Count > 10)
            SpreadsheetRecentColors.RemoveAt(SpreadsheetRecentColors.Count - 1);
    }

    public void RefreshWorkbookAfterExternalEdit()
    {
        if (string.IsNullOrWhiteSpace(ActiveWorkbookPath) || !File.Exists(ActiveWorkbookPath))
            return;

        string workbookPath = ActiveWorkbookPath;
        string? selectedSheet = SelectedSheet;
        LoadWorkbook(workbookPath);
        if (!string.IsNullOrWhiteSpace(selectedSheet) &&
            SheetNames.Contains(selectedSheet, StringComparer.OrdinalIgnoreCase))
        {
            SelectSheet(selectedSheet);
        }
    }

    public void EnterDocumentTab()
    {
        if (string.IsNullOrWhiteSpace(WorkbookPath) || SheetNames.Count == 0)
            return;

        _mainSheetBeforeDocument ??= SelectedSheet;
        string target = ResolveDocumentSheetName() ?? SheetNames[0];
        RememberDocumentSheet(target);
        _neraSessionHost.ActivateWorksheet(target);
    }

    public Task PrepareDocumentTabAsync() => Task.CompletedTask;

    public string? PreferredDocumentSheet => SheetNames.FirstOrDefault(name =>
                                                name.Equals(_documentSheetName, StringComparison.OrdinalIgnoreCase))
                                            ?? SheetNames.FirstOrDefault(name =>
                                                name.Equals("TTC", StringComparison.OrdinalIgnoreCase))
                                            ?? SelectedSheet;

    private string? ResolveDocumentSheetName()
        => SheetNames.FirstOrDefault(name =>
               name.Equals(_documentSheetName, StringComparison.OrdinalIgnoreCase))
           ?? SheetNames.FirstOrDefault(name =>
               name.Equals("TTC", StringComparison.OrdinalIgnoreCase))
           ?? SelectedSheet
           ?? SheetNames.FirstOrDefault();

    public void RememberDocumentSheet(string? sheetName)
    {
        string? match = SheetNames.FirstOrDefault(name =>
            name.Equals(sheetName, StringComparison.OrdinalIgnoreCase));
        if (string.IsNullOrWhiteSpace(match))
            return;

        _documentSheetName = match;
        UpdateDocumentSheetButtonSelection();
        OnPropertyChanged(nameof(PreferredDocumentSheet));
    }

    public bool SpreadsheetReloadPending => _spreadsheetReloadPending;

    public void MarkSpreadsheetReloaded()
        => _spreadsheetReloadPending = false;

    public void RestoreMainSheetAfterDocument()
    {
        if (string.IsNullOrWhiteSpace(WorkbookPath) || SheetNames.Count == 0)
        {
            _mainSheetBeforeDocument = null;
            return;
        }

        string target = SheetNames.FirstOrDefault(name =>
                            name.Equals(_mainSheetBeforeDocument, StringComparison.OrdinalIgnoreCase))
                        ?? SelectedSheet
                        ?? SheetNames[0];
        _mainSheetBeforeDocument = null;
        RefreshWindowTitle();

        // The active sheet is already updated cell-by-cell during save/recalculation.
        // Only switch collections when Main previously displayed another sheet.
        if (!string.Equals(SelectedSheet, target, StringComparison.OrdinalIgnoreCase))
            SelectedSheet = target;
    }

    [RelayCommand]
    public async Task RefreshWordFieldsAsync()
    {
        try
        {
            WordFields.Clear();
            SelectedWordField = null;
            if (string.IsNullOrWhiteSpace(WordPath) || !File.Exists(WordPath))
            {
                StatusMessage = "Select a Word document first.";
                return;
            }

            if (_platformServices.WordIntegration is not IWordFieldEditor editor || !editor.SupportsFieldEditing)
            {
                StatusMessage = "Field editing is not available on this platform.";
                return;
            }

            if (editor is OfficeJsWordBridgeIntegration &&
                _platformServices.OfficeBridge?.ConnectedWordClients == 0)
            {
                StatusMessage = "Open the H2 Word add-in before loading fields.";
                return;
            }

            IReadOnlyList<EditableWordField> fields = await Task.Run(() => editor.ReadEditableFields(WordPath));
            foreach (EditableWordField field in fields)
            {
                var row = new WordFieldRowViewModel(field)
                {
                    HasUpdateError = _failedWordFieldNames.Contains(field.Name)
                };
                WordFields.Add(row);
            }

            StatusMessage = $"Loaded {WordFields.Count} fields from {Path.GetFileName(WordPath)}";
        }
        catch (Exception ex)
        {
            _logger.Error("Could not load editable Word fields.", ex);
            StatusMessage = $"Field list error: {ex.Message}";
        }
    }

    [RelayCommand]
    public async Task RefreshWordSectionsAsync()
    {
        try
        {
            _loadingWordSections = true;
            WordSections.Clear();
            SelectedWordSection = null;
            if (string.IsNullOrWhiteSpace(WordPath) || !File.Exists(WordPath) ||
                _platformServices.WordIntegration is not IWordNavigation navigation ||
                !navigation.SupportsWordNavigation ||
                (navigation is OfficeJsWordBridgeIntegration && _platformServices.OfficeBridge?.ConnectedWordClients == 0))
            {
                return;
            }

            IReadOnlyList<WordSectionInfo> sections = await Task.Run(() => navigation.ReadSections(WordPath));
            foreach (WordSectionInfo section in sections)
                WordSections.Add(new WordSectionOption(section.Index, section.Name));
            SelectedWordSection = WordSections.FirstOrDefault();
        }
        catch (Exception ex)
        {
            _logger.Warning($"Could not load Word sections: {ex.Message}");
        }
        finally
        {
            _loadingWordSections = false;
        }
    }

    public async Task NavigateToWordFieldAsync(WordFieldRowViewModel? row)
    {
        if (row == null || string.IsNullOrWhiteSpace(WordPath))
            return;

        try
        {
            if (_platformServices.WordIntegration is not IWordNavigation navigation ||
                !navigation.SupportsWordNavigation)
            {
                throw new NotSupportedException("Word field navigation is not available on this platform.");
            }

            await Task.Run(() => navigation.NavigateToField(WordPath, row.Index));
            StatusMessage = $"Moved Word to field #{row.DisplayNumber}: {row.Name}";
        }
        catch (Exception ex)
        {
            _logger.Error("Could not navigate to the selected Word field.", ex);
            StatusMessage = $"Field navigation error: {ex.Message}";
        }
    }

    private async Task NavigateToWordSectionAsync(WordSectionOption section)
    {
        try
        {
            if (_platformServices.WordIntegration is not IWordNavigation navigation ||
                !navigation.SupportsWordNavigation)
            {
                return;
            }

            await Task.Run(() => navigation.NavigateToSection(WordPath, section.Index));
            StatusMessage = $"Moved Word to {section.Name}.";
        }
        catch (Exception ex)
        {
            _logger.Error("Could not navigate to the selected Word section.", ex);
            StatusMessage = $"Section navigation error: {ex.Message}";
        }
    }

    [RelayCommand]
    private async Task ApplySelectedWordFieldAsync()
    {
        WordFieldRowViewModel? selected = SelectedWordField;
        if (selected == null)
        {
            StatusMessage = "Select a field to edit.";
            return;
        }

        try
        {
            if (_platformServices.WordIntegration is not IWordFieldEditor editor || !editor.SupportsFieldEditing)
                throw new NotSupportedException("Field editing is not available on this platform.");

            selected.Format = MergeFieldFormat.Normalize(selected.Format);
            await Task.Run(() => editor.UpdateField(WordPath, selected.Index, selected.Name, selected.Format));
            int selectedIndex = selected.Index;
            await RefreshWordFieldsAsync();
            SelectedWordField = WordFields.FirstOrDefault(field => field.Index == selectedIndex);
            StatusMessage = $"Saved field #{selectedIndex + 1}.";
        }
        catch (Exception ex)
        {
            _logger.Error("Could not update the selected Word field.", ex);
            StatusMessage = $"Field edit error: {ex.Message}";
        }
    }

    public async Task<WordFieldRowViewModel?> SyncSelectedWordFieldFromWordAsync()
    {
        if (string.IsNullOrWhiteSpace(WordPath) ||
            _platformServices.WordIntegration is not IWordFieldEditor editor ||
            !editor.SupportsFieldEditing ||
            (editor is OfficeJsWordBridgeIntegration && _platformServices.OfficeBridge?.ConnectedWordClients == 0))
        {
            return null;
        }

        try
        {
            WordFieldSelection? selection = await Task.Run(() => editor.GetSelectedField(WordPath));
            if (selection == null)
                return null;

            WordFieldRowViewModel? row = selection.Index.HasValue
                ? WordFields.FirstOrDefault(item => item.Index == selection.Index.Value)
                : null;
            row ??= WordFields.FirstOrDefault(item =>
                item.Name.Equals(selection.Name, StringComparison.OrdinalIgnoreCase) &&
                string.Equals(MergeFieldFormat.Normalize(item.Format), MergeFieldFormat.Normalize(selection.Format), StringComparison.Ordinal) &&
                string.Equals(item.ResultText, selection.ResultText ?? string.Empty, StringComparison.Ordinal));
            row ??= WordFields.FirstOrDefault(item =>
                item.Name.Equals(selection.Name, StringComparison.OrdinalIgnoreCase) &&
                string.Equals(MergeFieldFormat.Normalize(item.Format), MergeFieldFormat.Normalize(selection.Format), StringComparison.Ordinal));
            if (row != null)
                SelectedWordField = row;
            return row;
        }
        catch
        {
            return null;
        }
    }

    public void InsertMergeFieldFromCell(SpreadsheetRowViewModel? row, int columnIndex, string? formatKey = null)
    {
        try
        {
            if (row == null)
            {
                StatusMessage = "Select a data row first.";
                return;
            }

            string fieldName = GetCellValue(row, 0).Trim();
            if (string.IsNullOrWhiteSpace(fieldName))
            {
                StatusMessage = "Selected row has no field name.";
                return;
            }

            fieldName = fieldName.Replace(" ", "_");
            columnIndex = Math.Max(0, columnIndex);
            List<string> values = row.Cells.Skip(1).Select(cell => cell.Value).ToList();
            string selectedFormat = MergeFieldFormat.Normalize(formatKey);
            var formatParts = new List<string>();
            if (columnIndex >= 2)
                formatParts.Add($"RUTGON{columnIndex - 2}");
            if (!string.IsNullOrWhiteSpace(selectedFormat))
                formatParts.Add(selectedFormat);

            string mergeFormat = string.Join(",", formatParts);
            string fieldCode = formatParts.Count == 0
                ? fieldName
                : $"{fieldName} \\@ \"{mergeFormat}\"";
            string displayText = MergeFieldFormatter.Apply(values.FirstOrDefault(), mergeFormat, values);

            if (_platformServices.WordIntegration is not IWordFieldInserter inserter || !inserter.SupportsMergeFieldInsertion)
            {
                StatusMessage = "Insert field requires Word COM on Windows or H2 Word Bridge add-in on macOS.";
                return;
            }

            inserter.InsertMergeField(fieldCode, displayText, SelectedFieldColor?.Hex);
            StatusMessage = $"Inserted MERGEFIELD {fieldCode}";
        }
        catch (Exception ex)
        {
            _logger.Error("Could not insert merge field.", ex);
            StatusMessage = $"Insert field error: {ex.Message}";
        }
    }

    private void ApplySelectedFieldColor(bool updateStatus)
    {
        if (SelectedFieldColor == null || string.IsNullOrWhiteSpace(WordPath) ||
            _platformServices.WordIntegration is not IWordFieldColorizer colorizer || !colorizer.SupportsFieldColoring)
        {
            return;
        }

        try
        {
            colorizer.ApplyFieldColor(WordPath, SelectedFieldColor.Hex);
            if (updateStatus)
                StatusMessage = $"Applied {SelectedFieldColor.Name} to Word merge fields.";
        }
        catch (Exception ex)
        {
            _logger.Error("Could not apply Word merge field color.", ex);
            StatusMessage = $"Field color error: {ex.Message}";
        }
    }

    private void SetUpdateProgress(double value, string stage)
    {
        UpdateProgress = Math.Clamp(value, 0, 100);
        UpdateProgressText = $"{UpdateProgress:0}% - {stage}";
    }

    private static Task<T> RunWordOperationAsync<T>(Func<T> operation)
    {
        if (!OperatingSystem.IsWindows())
            return Task.Run(operation);

        var completion = new TaskCompletionSource<T>(TaskCreationOptions.RunContinuationsAsynchronously);
        var thread = new Thread(() =>
        {
            try
            {
                completion.SetResult(operation());
            }
            catch (Exception ex)
            {
                completion.SetException(ex);
            }
        })
        {
            IsBackground = true,
            Name = "H2 Word Update"
        };
        thread.SetApartmentState(ApartmentState.STA);
        thread.Start();
        return completion.Task;
    }

    private void LoadSheet(string sheetName)
    {
        try
        {
            WorkbookTableData table = _sheetTableCache.TryGetValue(sheetName, out WorkbookTableData? cached)
                ? cached
                : _workbookReader.ReadTable(ActiveWorkbookPath, sheetName);
            _sheetTableCache[table.Name] = table;
            _activeTableData = table;
            IsFreezePaneActive = table.FreezePane is { IsFrozen: true };
            if (table.FreezePane is { IsFrozen: true } freezePane)
                _lastFreezePanes[table.Name] = freezePane;
            _activeColumnWidths = table.ColumnWidths?.ToList() ?? [];
            _activeSheetData = BuildSheetData(table);
            LoadEditableGrid(table);
            UpdateSheetButtonSelection();

            StatusMessage = $"Loaded sheet: {sheetName} ({SpreadsheetRows.Count} rows)";
        }
        catch (Exception ex)
        {
            _logger.Error($"Could not load sheet '{sheetName}'.", ex);
            StatusMessage = $"Sheet error: {ex.Message}";
        }
    }

    private void LoadEditableGrid(WorkbookTableData table)
    {
        if (!_sheetGridCache.TryGetValue(table.Name, out SpreadsheetGridState? state))
        {
            state = CreateSpreadsheetGridState(table);
            _sheetGridCache[table.Name] = state;
        }

        SheetColumnHeaders = state.Headers;
        SpreadsheetRows = state.DataRows;
        DocumentSpreadsheetRows = state.DocumentRows;
        SheetGridChanged?.Invoke(this, EventArgs.Empty);
    }

    private SpreadsheetGridState CreateSpreadsheetGridState(WorkbookTableData table)
    {
        string sheetName = table.Name;
        Action<int, int, string> cellChanged = (row, column, input) =>
            OnSpreadsheetCellChanged(sheetName, row, column, input);
        Action<int, double> rowHeightChanged = (row, height) =>
            OnSpreadsheetRowHeightChanged(sheetName, row, height);
        int columnCount = Math.Max(
            table.Headers.Count,
            table.Rows.Select(row => row.Count).DefaultIfEmpty(0).Max());

        if (columnCount == 0)
            columnCount = 1;

        var headers = new ObservableCollection<string>();
        var headerCells = new List<SpreadsheetCellViewModel>();
        for (int i = 0; i < columnCount; i++)
        {
            string header = i < table.Headers.Count ? table.Headers[i] : string.Empty;
            headers.Add(string.IsNullOrWhiteSpace(header) ? $"Column {i + 1}" : header);
            string? formula = table.Formulas != null && table.Formulas.Count > 0 &&
                              i < table.Formulas[0].Count
                ? table.Formulas[0][i]
                : null;
            WorkbookCellFormat format = table.CellFormats != null && table.CellFormats.Count > 0 &&
                                        i < table.CellFormats[0].Count
                ? table.CellFormats[0][i] ?? new WorkbookCellFormat(0)
                : new WorkbookCellFormat(0);
            headerCells.Add(new SpreadsheetCellViewModel(
                -1,
                i,
                header,
                formula,
                format,
                cellChanged));
        }

        var dataRows = new ObservableCollection<SpreadsheetRowViewModel>();
        var documentRows = new ObservableCollection<SpreadsheetRowViewModel>();
        double headerHeight = table.RowHeights != null && table.RowHeights.Count > 0 &&
                              table.RowHeights[0] is > 0
            ? table.RowHeights[0]!.Value
            : double.NaN;
        documentRows.Add(new SpreadsheetRowViewModel(
            0,
            headerCells,
            headerHeight,
            rowHeightChanged));
        for (int rowIndex = 0; rowIndex < table.Rows.Count; rowIndex++)
        {
            IReadOnlyList<string> row = table.Rows[rowIndex];
            var cells = new List<SpreadsheetCellViewModel>();
            for (int columnIndex = 0; columnIndex < columnCount; columnIndex++)
            {
                string value = columnIndex < row.Count ? row[columnIndex] : string.Empty;
                string? formula = table.Formulas != null && rowIndex + 1 < table.Formulas.Count &&
                                  columnIndex < table.Formulas[rowIndex + 1].Count
                    ? table.Formulas[rowIndex + 1][columnIndex]
                    : null;
                WorkbookCellFormat format = table.CellFormats != null && rowIndex + 1 < table.CellFormats.Count &&
                                            columnIndex < table.CellFormats[rowIndex + 1].Count
                    ? table.CellFormats[rowIndex + 1][columnIndex] ?? new WorkbookCellFormat(0)
                    : new WorkbookCellFormat(0);
                cells.Add(new SpreadsheetCellViewModel(
                    rowIndex,
                    columnIndex,
                    value,
                    formula,
                    format,
                    cellChanged));
            }

            double height = table.RowHeights != null && rowIndex + 1 < table.RowHeights.Count &&
                            table.RowHeights[rowIndex + 1] is > 0
                ? table.RowHeights[rowIndex + 1]!.Value
                : double.NaN;
            var rowViewModel = new SpreadsheetRowViewModel(
                rowIndex + 1,
                cells,
                height,
                rowHeightChanged);
            dataRows.Add(rowViewModel);
            documentRows.Add(rowViewModel);
        }

        return new SpreadsheetGridState(headers, dataRows, documentRows);
    }

    private void OnSpreadsheetCellChanged(
        string sheetName,
        int rowIndex,
        int columnIndex,
        string input)
    {
        if (!_sheetTableCache.ContainsKey(sheetName))
            return;

        _pendingCellInputs[(sheetName, rowIndex, columnIndex)] = input;
        if (rowIndex == -1 &&
            _sheetGridCache.TryGetValue(sheetName, out SpreadsheetGridState? state) &&
            columnIndex >= 0 && columnIndex < state.Headers.Count)
        {
            SpreadsheetCellViewModel? headerCell = GetDocumentCell(sheetName, rowIndex, columnIndex);
            string header = headerCell?.Value ?? string.Empty;
            state.Headers[columnIndex] = string.IsNullOrWhiteSpace(header)
                ? $"Column {columnIndex + 1}"
                : header;
        }
        if (_neraSessionHost.SetInput(
                sheetName,
                new CellAddress(rowIndex + 1, columnIndex),
                input))
        {
            IsWorkbookDirty = true;
            HasUnsavedSourceChanges = true;
            return;
        }
        UpdateCalculationValue(sheetName, rowIndex, columnIndex, input);
        UpdateCachedCellInput(sheetName, rowIndex, columnIndex);
        if (_nativeBatchEditDepth > 0)
        {
            _nativeBatchChanged = true;
            IsWorkbookDirty = true;
            HasUnsavedSourceChanges = true;
            return;
        }
        int recalculated = RecalculateDirtyFormulaCells();
        IsWorkbookDirty = true;
        HasUnsavedSourceChanges = true;
        StatusMessage = recalculated > 0
            ? $"Edited {CellReference(rowIndex, columnIndex)}; recalculated {recalculated} formula cell(s)"
            : $"Edited {CellReference(rowIndex, columnIndex)}";
    }

    private void OnSpreadsheetRowHeightChanged(string sheetName, int rowIndex, double height)
    {
        if (!_sheetTableCache.ContainsKey(sheetName) || double.IsNaN(height) || height <= 0)
            return;

        _dirtyLayoutSheets.Add(sheetName);
        UpdateCachedRowHeight(sheetName, rowIndex, height);
        IsWorkbookDirty = true;
        HasUnsavedSourceChanges = true;
        StatusMessage = $"Resized row {rowIndex + 2}";
    }

    private void UpdateCachedCellInput(string sheetName, int rowIndex, int columnIndex)
    {
        if (!_sheetTableCache.TryGetValue(sheetName, out WorkbookTableData? table) ||
            GetDocumentCell(sheetName, rowIndex, columnIndex) is not { } cell)
        {
            return;
        }

        IReadOnlyList<string> headers = table.Headers;
        IReadOnlyList<IReadOnlyList<string>> rows = table.Rows;
        if (rowIndex < 0)
        {
            List<string> changedHeaders = headers.ToList();
            EnsureListSize(changedHeaders, columnIndex + 1, string.Empty);
            changedHeaders[columnIndex] = cell.Value;
            headers = changedHeaders;
        }
        else
        {
            List<IReadOnlyList<string>> changedRows = rows.ToList();
            EnsureListSize<IReadOnlyList<string>>(changedRows, rowIndex + 1, []);
            List<string> changedRow = changedRows[rowIndex].ToList();
            EnsureListSize(changedRow, columnIndex + 1, string.Empty);
            changedRow[columnIndex] = cell.Value;
            changedRows[rowIndex] = changedRow;
            rows = changedRows;
        }

        int formulaRow = rowIndex + 1;
        List<IReadOnlyList<string?>> formulas = table.Formulas?.ToList() ?? [];
        EnsureListSize<IReadOnlyList<string?>>(formulas, formulaRow + 1, []);
        List<string?> changedFormulaRow = formulas[formulaRow].ToList();
        EnsureListSize<string?>(changedFormulaRow, columnIndex + 1, null);
        changedFormulaRow[columnIndex] = cell.Formula;
        formulas[formulaRow] = changedFormulaRow;

        StoreCachedTable(table with
        {
            Headers = headers,
            Rows = rows,
            Formulas = formulas
        });
    }

    private void UpdateCachedCellFormat(
        string sheetName,
        int rowIndex,
        int columnIndex,
        WorkbookCellFormat format)
    {
        if (!_sheetTableCache.TryGetValue(sheetName, out WorkbookTableData? table))
            return;

        int formatRow = rowIndex + 1;
        List<IReadOnlyList<WorkbookCellFormat?>> formats = table.CellFormats?.ToList() ?? [];
        EnsureListSize<IReadOnlyList<WorkbookCellFormat?>>(formats, formatRow + 1, []);
        List<WorkbookCellFormat?> changedRow = formats[formatRow].ToList();
        EnsureListSize<WorkbookCellFormat?>(changedRow, columnIndex + 1, null);
        changedRow[columnIndex] = format;
        formats[formatRow] = changedRow;
        StoreCachedTable(table with { CellFormats = formats });
    }

    private void UpdateCachedRowHeight(string sheetName, int rowIndex, double height)
    {
        if (!_sheetTableCache.TryGetValue(sheetName, out WorkbookTableData? table))
            return;

        int heightIndex = rowIndex + 1;
        List<double?> heights = table.RowHeights?.ToList() ?? [];
        EnsureListSize<double?>(heights, heightIndex + 1, null);
        heights[heightIndex] = height;
        StoreCachedTable(table with { RowHeights = heights });
    }

    private void StoreCachedTable(WorkbookTableData table)
    {
        _sheetTableCache[table.Name] = table;
        if (_activeTableData == null ||
            !_activeTableData.Name.Equals(table.Name, StringComparison.OrdinalIgnoreCase))
        {
            return;
        }

        _activeTableData = table;
        _activeSheetData = BuildSheetData(table);
    }

    private static void EnsureListSize<T>(List<T> values, int requiredCount, T defaultValue)
    {
        while (values.Count < requiredCount)
            values.Add(defaultValue);
    }

    [RelayCommand]
    private void OpenWordDocument()
    {
        if (string.IsNullOrWhiteSpace(WordPath) || !File.Exists(WordPath))
        {
            StatusMessage = "Select a Word document first.";
            return;
        }

        OpenOrActivateWordDocument(WordPath);
        StatusMessage = $"Linked Word document: {Path.GetFileName(WordPath)}";
    }

    private WorkbookTableData BuildCurrentTable()
    {
        string name = _activeTableData?.Name ?? SelectedSheet ?? string.Empty;
        IReadOnlyList<SpreadsheetCellViewModel> headerCells = DocumentSpreadsheetRows.Count > 0
            ? DocumentSpreadsheetRows[0].Cells
            : [];
        List<string> headers = headerCells.Count > 0
            ? headerCells.Select(cell => cell.Value).ToList()
            : SheetColumnHeaders.ToList();
        List<IReadOnlyList<string>> rows = SpreadsheetRows
            .Select(row => row.Cells.Select(cell => cell.Value).ToList())
            .Cast<IReadOnlyList<string>>()
            .ToList();

        var formulas = new List<IReadOnlyList<string?>>
        {
            headerCells.Count > 0
                ? headerCells.Select(cell => cell.Formula).ToList()
                : _activeTableData?.Formulas?.FirstOrDefault()?.ToList() ?? []
        };
        formulas.AddRange(SpreadsheetRows.Select(row =>
            (IReadOnlyList<string?>)row.Cells.Select(cell => cell.Formula).ToList()));

        var formats = new List<IReadOnlyList<WorkbookCellFormat?>>
        {
            headerCells.Count > 0
                ? headerCells.Select(cell => (WorkbookCellFormat?)cell.Format).ToList()
                : _activeTableData?.CellFormats?.FirstOrDefault()?.ToList() ?? []
        };
        formats.AddRange(SpreadsheetRows.Select(row =>
            (IReadOnlyList<WorkbookCellFormat?>)row.Cells
                .Select(cell => (WorkbookCellFormat?)cell.Format)
                .ToList()));

        var rowHeights = new List<double?>
        {
            DocumentSpreadsheetRows.Count > 0 && !double.IsNaN(DocumentSpreadsheetRows[0].Height) &&
            DocumentSpreadsheetRows[0].Height > 0
                ? DocumentSpreadsheetRows[0].Height
                : _activeTableData?.RowHeights?.FirstOrDefault()
        };
        rowHeights.AddRange(SpreadsheetRows.Select(row =>
            double.IsNaN(row.Height) || row.Height <= 0 ? null : (double?)row.Height));

        return new WorkbookTableData(
            name,
            headers,
            rows,
            formulas,
            formats,
            _activeColumnWidths,
            rowHeights,
            _activeTableData?.FreezePane);
    }

    public WorkbookFreezePane? GetActiveFreezePane()
        => _activeTableData?.FreezePane;

    public WorkbookFreezePane? SetFreezePaneEnabled(
        bool enabled,
        int selectedGridRow,
        int selectedColumn)
    {
        if (_activeTableData == null)
            return null;

        WorkbookTableData table = _activeTableData;
        WorkbookFreezePane? current = table.FreezePane is { IsFrozen: true } pane ? pane : null;
        WorkbookFreezePane? requested;

        if (!enabled)
        {
            if (current != null)
                _lastFreezePanes[table.Name] = current;
            requested = null;
        }
        else if (current != null)
        {
            requested = current;
        }
        else if (_lastFreezePanes.TryGetValue(table.Name, out WorkbookFreezePane? remembered))
        {
            requested = remembered;
        }
        else
        {
            int frozenRows = Math.Clamp(selectedGridRow, 0, Math.Max(0, DocumentSpreadsheetRows.Count - 1));
            int frozenColumns = Math.Clamp(selectedColumn, 0, Math.Max(0, SheetColumnHeaders.Count - 1));
            if (frozenRows == 0 && frozenColumns == 0)
            {
                frozenRows = DocumentSpreadsheetRows.Count > 1 ? 1 : 0;
                frozenColumns = SheetColumnHeaders.Count > 1 ? 1 : 0;
            }

            requested = frozenRows == 0 && frozenColumns == 0
                ? null
                : new WorkbookFreezePane(
                    frozenRows,
                    frozenColumns,
                    $"{ColumnName(frozenColumns)}{frozenRows + 1}");
        }

        if (current == requested)
        {
            IsFreezePaneActive = requested is { IsFrozen: true };
            return requested;
        }

        StoreCachedTable(table with { FreezePane = requested });
        _dirtyLayoutSheets.Add(table.Name);
        _dirtyFreezePaneSheets.Add(table.Name);
        IsFreezePaneActive = requested is { IsFrozen: true };
        IsWorkbookDirty = true;
        HasUnsavedSourceChanges = true;
        StatusMessage = IsFreezePaneActive
            ? $"Freeze enabled at {requested!.TopLeftCell}"
            : "Freeze disabled";
        return requested;
    }

    private void CacheActiveTable()
    {
        if (_activeTableData == null)
            return;

        WorkbookTableData table = BuildCurrentTable();
        _activeTableData = table;
        _activeSheetData = BuildSheetData(table);
        _sheetTableCache[table.Name] = table;
    }

    public bool EnsureNativeColumnCount(int requiredCount)
    {
        if (_activeTableData == null || requiredCount <= SheetColumnHeaders.Count ||
            DocumentSpreadsheetRows.Count == 0)
        {
            return false;
        }

        string sheetName = _activeTableData.Name;
        var widths = _activeColumnWidths.ToList();
        while (SheetColumnHeaders.Count < requiredCount)
        {
            int columnIndex = SheetColumnHeaders.Count;
            SheetColumnHeaders.Add($"Column {columnIndex + 1}");
            DocumentSpreadsheetRows[0].AddCell(new SpreadsheetCellViewModel(
                -1,
                columnIndex,
                string.Empty,
                null,
                new WorkbookCellFormat(0),
                (row, column, input) => OnSpreadsheetCellChanged(sheetName, row, column, input)));

            for (int rowIndex = 0; rowIndex < SpreadsheetRows.Count; rowIndex++)
            {
                SpreadsheetRows[rowIndex].AddCell(new SpreadsheetCellViewModel(
                    rowIndex,
                    columnIndex,
                    string.Empty,
                    null,
                    new WorkbookCellFormat(0),
                    (row, column, input) => OnSpreadsheetCellChanged(sheetName, row, column, input)));
            }

            widths.Add(null);
        }

        _activeColumnWidths = widths;
        CacheActiveTable();
        SheetGridChanged?.Invoke(this, EventArgs.Empty);
        return true;
    }

    public bool EnsureNativeGridSize(int requiredRowCount, int requiredColumnCount)
    {
        bool changed = EnsureNativeColumnCount(requiredColumnCount);
        if (_activeTableData == null || DocumentSpreadsheetRows.Count == 0)
            return changed;

        string sheetName = _activeTableData.Name;
        bool rowsChanged = false;
        while (DocumentSpreadsheetRows.Count < requiredRowCount)
        {
            int rowIndex = SpreadsheetRows.Count;
            var cells = new List<SpreadsheetCellViewModel>();
            for (int columnIndex = 0; columnIndex < SheetColumnHeaders.Count; columnIndex++)
            {
                cells.Add(new SpreadsheetCellViewModel(
                    rowIndex,
                    columnIndex,
                    string.Empty,
                    null,
                    new WorkbookCellFormat(0),
                    (row, column, input) => OnSpreadsheetCellChanged(sheetName, row, column, input)));
            }

            var row = new SpreadsheetRowViewModel(
                rowIndex + 1,
                cells,
                double.NaN,
                (row, height) => OnSpreadsheetRowHeightChanged(sheetName, row, height));
            SpreadsheetRows.Add(row);
            DocumentSpreadsheetRows.Add(row);
            rowsChanged = true;
        }

        if (!rowsChanged)
            return changed;

        CacheActiveTable();
        SheetGridChanged?.Invoke(this, EventArgs.Empty);
        return true;
    }

    public bool ActivateDocumentWorksheet(string? sheetName)
        => _neraSessionHost.ActivateWorksheet(sheetName);

    public void SetDocumentRowFilter(string? filterText)
    {
        try
        {
            _neraSessionHost.SetColumnBFilter(filterText);
        }
        catch (Exception ex)
        {
            _logger.Warning($"Could not filter the Document sheet: {ex.Message}");
            StatusMessage = $"Filter error: {ex.Message}";
        }
    }

    public SpreadsheetCellViewModel? GetDocumentCellViewModel(
        string? sheetName,
        int spreadsheetRow,
        int columnIndex)
        => GetDocumentCell(sheetName, spreadsheetRow - 1, columnIndex);

    private void NeraSession_CellsChanged(object? sender, NeraCellRangeChanged e)
    {
        if (_restoringUnsupportedFormulaCache)
            return;

        long cellCount = (long)e.Range.RowCount * e.Range.ColumnCount;
        IEnumerable<CellAddress> addresses = cellCount <= 200_000
            ? EnumerateAddresses(e.Range)
            : e.Worksheet.EnumerateUsedCells()
                .Where(pair => e.Range.Contains(pair.Key))
                .Select(pair => pair.Key);

        int changed = 0;
        foreach (CellAddress address in addresses.Distinct())
        {
            if (ApplyNeraCellChange(e.Worksheet, address))
                changed++;
        }

        if (changed == 0)
            return;

        IsWorkbookDirty = true;
        HasUnsavedSourceChanges = true;
        StatusMessage = changed == 1
            ? $"Edited {e.Worksheet.Name}!{e.Range.TopLeft.ToA1()}"
            : $"Updated {changed} spreadsheet cells";
    }

    private bool ApplyNeraCellChange(Worksheet worksheet, CellAddress address)
    {
        string sheetName = worksheet.Name;
        if (!_sheetTableCache.TryGetValue(sheetName, out WorkbookTableData? table))
            return false;

        int rowIndex = address.RowIndex - 1;
        int columnIndex = address.ColumnIndex;
        if (ReferenceEquals(worksheet, _neraSessionHost.Session?.ActiveWorksheet) &&
            string.Equals(SelectedSheet, sheetName, StringComparison.OrdinalIgnoreCase))
        {
            EnsureNativeGridSize(address.RowIndex + 1, columnIndex + 1);
            table = _sheetTableCache[sheetName];
        }

        CellData neraCell = worksheet.GetCell(address);
        string nextValue = neraCell.Value.ToString();
        string? nextFormula = NormalizeFormula(neraCell.Formula);
        string previousValue = GetCachedCellValue(sheetName, rowIndex, columnIndex);
        string? previousFormula = NormalizeFormula(GetCachedFormula(sheetName, rowIndex, columnIndex));
        if (neraCell.Value.Kind == CellValueKind.Error &&
            string.Equals(nextValue, "#NAME?", StringComparison.OrdinalIgnoreCase) &&
            !string.IsNullOrEmpty(previousValue) &&
            string.Equals(previousFormula, nextFormula, StringComparison.Ordinal))
        {
            _restoringUnsupportedFormulaCache = true;
            try
            {
                worksheet.SetCell(
                    address,
                    new CellData(
                        ParseNeraCachedValue(previousValue),
                        neraCell.Formula,
                        neraCell.StyleId));
            }
            finally
            {
                _restoringUnsupportedFormulaCache = false;
            }
            return false;
        }
        string localizedValue = LocalizeFormulaTextResult(neraCell, nextFormula, nextValue);
        if (!string.Equals(localizedValue, nextValue, StringComparison.Ordinal))
        {
            _restoringUnsupportedFormulaCache = true;
            try
            {
                neraCell = new CellData(
                    CellValue.FromText(localizedValue),
                    neraCell.Formula,
                    neraCell.StyleId);
                worksheet.SetCell(address, neraCell);
                nextValue = localizedValue;
            }
            finally
            {
                _restoringUnsupportedFormulaCache = false;
            }
        }
        WorkbookCellFormat previousFormat = GetCachedCellFormat(table, rowIndex, columnIndex);
        CellStyle neraStyle = worksheet.GetEffectiveStyle(address, _neraSessionHost.Session!.Workbook.Styles);
        WorkbookCellFormat nextFormat = ToWorkbookCellFormat(neraStyle, previousFormat.StyleIndex);

        bool valueChanged = !string.Equals(previousValue, nextValue, StringComparison.Ordinal);
        bool formulaChanged = !string.Equals(previousFormula, nextFormula, StringComparison.Ordinal);
        var styleKey = (sheetName, rowIndex, columnIndex);
        int previousNeraStyleId = _neraStyleIds.GetValueOrDefault(styleKey, CellStyleCatalog.DefaultStyleId);
        bool formatChanged = previousNeraStyleId != neraCell.StyleId;
        _neraStyleIds[styleKey] = neraCell.StyleId;
        if (!valueChanged && !formulaChanged && !formatChanged)
            return false;

        SpreadsheetCellViewModel? projected = GetDocumentCell(sheetName, rowIndex, columnIndex);
        if (valueChanged || formulaChanged)
        {
            projected?.ApplySavedValue(nextValue, nextFormula);
            if (nextFormula is not null)
                projected?.SetCalculatedValue(nextValue, nextValue);

            if (formulaChanged || nextFormula is null)
            {
                _pendingCellInputs[(sheetName, rowIndex, columnIndex)] =
                    nextFormula is null ? nextValue : $"={nextFormula}";
            }
            if (nextFormula is not null && valueChanged)
                _pendingFormulaCachedValues[(sheetName, rowIndex, columnIndex)] = nextValue;
        }

        if (formatChanged)
        {
            projected?.ReplaceFormat(nextFormat);
            _pendingCellFormats[(sheetName, rowIndex, columnIndex)] = nextFormat;
        }

        StoreCachedTable(ApplyNeraCellToTable(
            table,
            rowIndex,
            columnIndex,
            nextValue,
            nextFormula,
            nextFormat));
        return true;
    }

    private void NeraSession_DimensionsChanged(object? sender, NeraDimensionChanged e)
    {
        if (!_sheetTableCache.TryGetValue(e.Worksheet.Name, out WorkbookTableData? table))
            return;

        DimensionChangedEventArgs change = e.Change;
        if (change.Axis == WorksheetAxis.Row)
        {
            List<double?> heights = table.RowHeights?.ToList() ?? [];
            for (int offset = 0; offset < change.Count; offset++)
            {
                int spreadsheetRow = change.Index + offset;
                EnsureListSize<double?>(heights, spreadsheetRow + 1, null);
                double height = e.Worksheet.Dimensions.GetUnhiddenRowHeight(spreadsheetRow);
                heights[spreadsheetRow] = height;
                if (_sheetGridCache.TryGetValue(e.Worksheet.Name, out SpreadsheetGridState? state) &&
                    spreadsheetRow < state.DocumentRows.Count)
                {
                    state.DocumentRows[spreadsheetRow].ApplyHeight(height);
                }
            }
            table = table with { RowHeights = heights };
        }
        else
        {
            List<double?> widths = table.ColumnWidths?.ToList() ?? [];
            for (int offset = 0; offset < change.Count; offset++)
            {
                int column = change.Index + offset;
                EnsureListSize<double?>(widths, column + 1, null);
                widths[column] = e.Worksheet.Dimensions.GetUnhiddenColumnWidth(column);
            }
            table = table with { ColumnWidths = widths };
            if (string.Equals(_activeTableData?.Name, e.Worksheet.Name, StringComparison.OrdinalIgnoreCase))
                _activeColumnWidths = widths;
        }

        StoreCachedTable(table);
        _dirtyLayoutSheets.Add(e.Worksheet.Name);
        IsWorkbookDirty = true;
        HasUnsavedSourceChanges = true;
    }

    private void NeraSession_ViewChanged(object? sender, SpreadsheetViewChangedEventArgs e)
    {
        if (!_sheetTableCache.TryGetValue(e.Worksheet.Name, out WorkbookTableData? table))
            return;

        WorkbookFreezePane? pane = e.FrozenRows == 0 && e.FrozenColumns == 0
            ? null
            : new WorkbookFreezePane(
                e.FrozenRows,
                e.FrozenColumns,
                $"{ColumnName(e.FrozenColumns)}{e.FrozenRows + 1}");
        if (table.FreezePane == pane)
            return;

        StoreCachedTable(table with { FreezePane = pane });
        _dirtyLayoutSheets.Add(e.Worksheet.Name);
        _dirtyFreezePaneSheets.Add(e.Worksheet.Name);
        if (string.Equals(SelectedSheet, e.Worksheet.Name, StringComparison.OrdinalIgnoreCase))
            IsFreezePaneActive = pane is { IsFrozen: true };
        IsWorkbookDirty = true;
        HasUnsavedSourceChanges = true;
    }

    private static IEnumerable<CellAddress> EnumerateAddresses(CellRange range)
    {
        for (int row = range.Top; row <= range.Bottom; row++)
        {
            for (int column = range.Left; column <= range.Right; column++)
                yield return new CellAddress(row, column);
        }
    }

    private static string? NormalizeFormula(string? formula)
        => string.IsNullOrWhiteSpace(formula) ? null : formula.Trim().TrimStart('=');

    private static WorkbookCellFormat GetCachedCellFormat(
        WorkbookTableData table,
        int rowIndex,
        int columnIndex)
    {
        int formatRow = rowIndex + 1;
        return table.CellFormats is not null &&
               formatRow >= 0 && formatRow < table.CellFormats.Count &&
               columnIndex >= 0 && columnIndex < table.CellFormats[formatRow].Count
            ? table.CellFormats[formatRow][columnIndex] ?? new WorkbookCellFormat(0)
            : new WorkbookCellFormat(0);
    }

    private static WorkbookTableData ApplyNeraCellToTable(
        WorkbookTableData table,
        int rowIndex,
        int columnIndex,
        string value,
        string? formula,
        WorkbookCellFormat format)
    {
        IReadOnlyList<string> headers = table.Headers;
        IReadOnlyList<IReadOnlyList<string>> rows = table.Rows;
        if (rowIndex < 0)
        {
            List<string> changedHeaders = headers.ToList();
            EnsureListSize(changedHeaders, columnIndex + 1, string.Empty);
            changedHeaders[columnIndex] = value;
            headers = changedHeaders;
        }
        else
        {
            List<IReadOnlyList<string>> changedRows = rows.ToList();
            EnsureListSize<IReadOnlyList<string>>(changedRows, rowIndex + 1, []);
            List<string> changedRow = changedRows[rowIndex].ToList();
            EnsureListSize(changedRow, columnIndex + 1, string.Empty);
            changedRow[columnIndex] = value;
            changedRows[rowIndex] = changedRow;
            rows = changedRows;
        }

        int storageRow = rowIndex + 1;
        List<IReadOnlyList<string?>> formulas = table.Formulas?.ToList() ?? [];
        EnsureListSize<IReadOnlyList<string?>>(formulas, storageRow + 1, []);
        List<string?> formulaRow = formulas[storageRow].ToList();
        EnsureListSize<string?>(formulaRow, columnIndex + 1, null);
        formulaRow[columnIndex] = formula;
        formulas[storageRow] = formulaRow;

        List<IReadOnlyList<WorkbookCellFormat?>> formats = table.CellFormats?.ToList() ?? [];
        EnsureListSize<IReadOnlyList<WorkbookCellFormat?>>(formats, storageRow + 1, []);
        List<WorkbookCellFormat?> formatRow = formats[storageRow].ToList();
        EnsureListSize<WorkbookCellFormat?>(formatRow, columnIndex + 1, null);
        formatRow[columnIndex] = format;
        formats[storageRow] = formatRow;

        return table with
        {
            Headers = headers,
            Rows = rows,
            Formulas = formulas,
            CellFormats = formats
        };
    }

    private static WorkbookCellFormat ToWorkbookCellFormat(CellStyle style, uint sourceStyleIndex)
        => new(
            sourceStyleIndex,
            style.Font.Family,
            style.Font.Size,
            ToHex(style.Font.Color),
            style.Font.Weight >= 600,
            style.Font.Italic,
            style.Font.Underline || style.Font.DoubleUnderline,
            style.Font.StrikeThrough,
            style.Fill.IsVisible ? ToHex(style.Fill.Color) : null,
            style.NumberFormat.FormatCode,
            style.Alignment.Horizontal.ToString().ToLowerInvariant(),
            style.Alignment.Vertical.ToString().ToLowerInvariant(),
            style.Alignment.WrapText);

    private static string ToHex(ColorRgba color)
        => $"#{color.Red:X2}{color.Green:X2}{color.Blue:X2}";

    private static CellValue ParseNeraCachedValue(string value)
    {
        if (bool.TryParse(value, out bool boolean))
            return CellValue.FromBoolean(boolean);
        if (double.TryParse(
                value,
                NumberStyles.Float | NumberStyles.AllowThousands,
                CultureInfo.InvariantCulture,
                out double number) && double.IsFinite(number))
        {
            return CellValue.FromNumber(number);
        }
        return CellValue.FromText(value);
    }

    private static string LocalizeFormulaTextResult(
        CellData cell,
        string? formula,
        string value)
    {
        if (cell.Value.Kind != CellValueKind.Text ||
            string.IsNullOrWhiteSpace(formula) ||
            !formula.Contains('&'))
        {
            return value;
        }

        return Regex.Replace(
            value,
            @"(?<![\p{L}\d])(-?\d+)\.(\d+)(?![\p{L}\d])",
            "$1,$2",
            RegexOptions.CultureInvariant);
    }

    private bool OpenDocumentSpreadsheetSession(byte[] workbookBytes)
    {
        try
        {
            CloseCalculationWorkbook();
            SpreadsheetSession session = _neraSessionHost.Load(workbookBytes);
            _neraStyleIds.Clear();
            foreach (Worksheet worksheet in session.Workbook.Worksheets)
            {
                foreach ((CellAddress address, CellData cell) in worksheet.EnumerateUsedCells())
                {
                    _neraStyleIds[(worksheet.Name, address.RowIndex - 1, address.ColumnIndex)] = cell.StyleId;
                }
            }
            SpreadsheetEditorStatus = "NeraSpreadSheet + OpenXML";
            return true;
        }
        catch (Exception ex)
        {
            _neraSessionHost.Clear();
            _logger.Warning($"Nera spreadsheet session could not open the workbook: {ex.Message}");
            SpreadsheetEditorStatus = "NeraSpreadSheet unavailable; using calculation fallback";
            return false;
        }
    }

    private void OpenCalculationWorkbook(string path)
    {
        CloseCalculationWorkbook();
        if (string.IsNullOrWhiteSpace(path) || !File.Exists(path))
            return;

        try
        {
            OpenCalculationWorkbook(_workbookReader.ReadTables(path));
        }
        catch (Exception ex)
        {
            _logger.Warning($"In-memory formula engine could not open '{path}': {ex.Message}");
        }
    }

    public async Task<bool> SaveWorkbookAsync()
    {
        if (IsSavingWorkbook)
            return false;

        try
        {
            WorkbookSaveBatch batch = CreateWorkbookSaveBatch();
            IsSavingWorkbook = true;
            StatusMessage = $"Saving workbook: {Path.GetFileName(batch.WorkbookPath)}";
            await Task.Run(() => WriteWorkbookSaveBatch(batch));
            CompleteWorkbookSave(batch);
            return true;
        }
        catch (Exception ex)
        {
            _logger.Error("Could not save workbook.", ex);
            StatusMessage = $"Save error: {ex.Message}";
            return false;
        }
        finally
        {
            IsSavingWorkbook = false;
        }
    }

    private WorkbookSaveBatch CreateWorkbookSaveBatch()
    {
        string workbookPath = ActiveWorkbookPath;
        if (string.IsNullOrWhiteSpace(workbookPath) || string.IsNullOrWhiteSpace(SelectedSheet))
            throw new InvalidOperationException("Select a workbook first.");

        KeyValuePair<(string Sheet, int Row, int Column), string>[] inputs =
            _pendingCellInputs.ToArray();
        KeyValuePair<(string Sheet, int Row, int Column), string>[] formulaCaches =
            _pendingFormulaCachedValues.ToArray();
        KeyValuePair<(string Sheet, int Row, int Column), WorkbookCellFormat>[] formats =
            _pendingCellFormats.ToArray();
        Dictionary<string, WorkbookTableData> layoutTables = _dirtyLayoutSheets
            .Where(_sheetTableCache.ContainsKey)
            .ToDictionary(name => name, name => _sheetTableCache[name], StringComparer.OrdinalIgnoreCase);
        HashSet<string> freezeSheets = _dirtyFreezePaneSheets
            .ToHashSet(StringComparer.OrdinalIgnoreCase);

        var cellEdits = inputs.Select(item => new WorkbookCellEdit(
            item.Key.Sheet,
            CellReference(item.Key.Row, item.Key.Column),
            item.Value,
            GetCachedCellValue(item.Key.Sheet, item.Key.Row, item.Key.Column))).ToList();
        HashSet<(string Sheet, int Row, int Column)> inputKeys = inputs
            .Select(item => item.Key)
            .ToHashSet();
        foreach (KeyValuePair<(string Sheet, int Row, int Column), string> item in formulaCaches)
        {
            if (inputKeys.Contains(item.Key) ||
                GetCachedFormula(item.Key.Sheet, item.Key.Row, item.Key.Column) is not { } formula)
                continue;

            cellEdits.Add(new WorkbookCellEdit(
                item.Key.Sheet,
                CellReference(item.Key.Row, item.Key.Column),
                $"={formula}",
                item.Value));
        }

        return new WorkbookSaveBatch(
            workbookPath,
            inputs,
            formulaCaches,
            formats,
            layoutTables,
            freezeSheets,
            cellEdits,
            formats.Select(item => ToAbsoluteFormatEdit(
                item.Key.Sheet,
                CellReference(item.Key.Row, item.Key.Column),
                item.Value)).ToList(),
            layoutTables.Select(item => new WorkbookSheetLayoutEdit(
                item.Key,
                item.Value.ColumnWidths ?? [],
                item.Value.RowHeights ?? [],
                item.Value.FreezePane,
                freezeSheets.Contains(item.Key))).ToList());
    }

    private void WriteWorkbookSaveBatch(WorkbookSaveBatch batch)
        => _workbookReader.ApplyChanges(
            batch.WorkbookPath,
            batch.CellEdits,
            batch.FormatEdits,
            batch.LayoutEdits);

    private void CompleteWorkbookSave(WorkbookSaveBatch batch)
    {
        foreach (KeyValuePair<(string Sheet, int Row, int Column), string> item in batch.Inputs)
        {
            if (_pendingCellInputs.TryGetValue(item.Key, out string? current) && current == item.Value)
                _pendingCellInputs.Remove(item.Key);
        }

        foreach (KeyValuePair<(string Sheet, int Row, int Column), string> item in batch.FormulaCaches)
        {
            if (_pendingFormulaCachedValues.TryGetValue(item.Key, out string? current) && current == item.Value)
                _pendingFormulaCachedValues.Remove(item.Key);
        }

        foreach (KeyValuePair<(string Sheet, int Row, int Column), WorkbookCellFormat> item in batch.Formats)
        {
            if (_pendingCellFormats.TryGetValue(item.Key, out WorkbookCellFormat? current) && current == item.Value)
                _pendingCellFormats.Remove(item.Key);
        }

        foreach ((string sheetName, WorkbookTableData savedTable) in batch.LayoutTables)
        {
            if (_sheetTableCache.TryGetValue(sheetName, out WorkbookTableData? current) &&
                ReferenceEquals(current, savedTable))
            {
                _dirtyLayoutSheets.Remove(sheetName);
                if (batch.FreezeSheets.Contains(sheetName))
                    _dirtyFreezePaneSheets.Remove(sheetName);
            }
        }

        IsWorkbookDirty = _pendingCellInputs.Count > 0 ||
                          _pendingFormulaCachedValues.Count > 0 ||
                          _pendingCellFormats.Count > 0 ||
                          _dirtyLayoutSheets.Count > 0;
        HasUnsavedSourceChanges = IsWorkbookDirty;
        PublishBridgeContext();
        RefreshWindowTitle();
        StatusMessage = $"Saved workbook: {Path.GetFileName(batch.WorkbookPath)}";
    }

    private void OpenCalculationWorkbook(IReadOnlyList<WorkbookTableData> tables)
    {
        CloseCalculationWorkbook();
        try
        {
            var workbook = new XLWorkbook();
            foreach (WorkbookTableData table in tables)
            {
                IXLWorksheet worksheet = workbook.AddWorksheet(table.Name);
                for (int column = 0; column < table.Headers.Count; column++)
                    SetCalculationCellValue(worksheet.Cell(1, column + 1), table.Headers[column]);
                for (int row = 0; row < table.Rows.Count; row++)
                {
                    IReadOnlyList<string> values = table.Rows[row];
                    for (int column = 0; column < values.Count; column++)
                        SetCalculationCellValue(worksheet.Cell(row + 2, column + 1), values[column]);
                }
            }

            foreach (WorkbookTableData table in tables)
            {
                if (table.Formulas == null || !workbook.TryGetWorksheet(table.Name, out IXLWorksheet? worksheet))
                    continue;

                for (int row = 0; row < table.Formulas.Count; row++)
                {
                    IReadOnlyList<string?> formulas = table.Formulas[row];
                    for (int column = 0; column < formulas.Count; column++)
                    {
                        string? formula = formulas[column];
                        if (string.IsNullOrWhiteSpace(formula))
                            continue;
                        try
                        {
                            worksheet.Cell(row + 1, column + 1).FormulaA1 = formula.TrimStart('=').Replace(';', ',');
                            _calculationFormulaCells.Add((table.Name, row - 1, column));
                        }
                        catch (Exception ex)
                        {
                            _logger.Warning($"Formula preview skipped {table.Name}!{ColumnName(column)}{row + 1}: {ex.Message}");
                        }
                    }
                }
            }

            _calculationWorkbook = workbook;
        }
        catch (Exception ex)
        {
            _logger.Warning($"In-memory formula engine could not build the workbook model: {ex.Message}");
        }
    }

    private static void SetCalculationCellValue(IXLCell cell, string? input)
    {
        string value = input ?? string.Empty;
        if (value.Length == 0)
            return;
        if (TryParseCalculationNumber(value, out double number))
        {
            cell.Value = number;
        }
        else if (bool.TryParse(value, out bool boolean))
        {
            cell.Value = boolean;
        }
        else
        {
            cell.Value = value;
        }
    }

    public void CloseInMemoryWorkbook()
    {
        _neraSessionHost.Clear();
        _neraStyleIds.Clear();
        CloseCalculationWorkbook();
    }

    private void CloseCalculationWorkbook()
    {
        _calculationWorkbook?.Dispose();
        _calculationWorkbook = null;
        _calculationFormulaCells.Clear();
    }

    private int RefreshRecalculatedValuesInPlace()
    {
        if (string.IsNullOrWhiteSpace(ActiveWorkbookPath))
            return 0;

        IReadOnlyList<WorkbookTableData> refreshedTables = _workbookReader.ReadTables(ActiveWorkbookPath);
        int changedCells = 0;
        foreach (WorkbookTableData table in refreshedTables)
        {
            _sheetTableCache[table.Name] = table;
            if (!_sheetGridCache.TryGetValue(table.Name, out SpreadsheetGridState? state))
                continue;

            int? changed = ApplyRefreshedTable(state, table);
            if (changed.HasValue)
                changedCells += changed.Value;
            else
                _sheetGridCache.Remove(table.Name);
        }

        WorkbookTableData? active = refreshedTables.FirstOrDefault(table =>
            table.Name.Equals(SelectedSheet, StringComparison.OrdinalIgnoreCase));
        if (active == null)
            return changedCells;

        if (!_sheetGridCache.TryGetValue(active.Name, out SpreadsheetGridState? activeState) ||
            !ReferenceEquals(SheetColumnHeaders, activeState.Headers))
        {
            LoadSheet(active.Name);
            return changedCells;
        }

        _activeTableData = active;
        _activeSheetData = BuildSheetData(active);
            _activeColumnWidths = active.ColumnWidths?.ToList() ?? [];
        if (_activeTableData != null)
            PublishWorkbookToBridge(_activeTableData);
        return changedCells;
    }

    private static int? ApplyRefreshedTable(SpreadsheetGridState state, WorkbookTableData table)
    {
        int requiredRows = table.Rows.Count + 1;
        int requiredColumns = Math.Max(
            table.Headers.Count,
            table.Rows.Select(row => row.Count).DefaultIfEmpty(0).Max());
        requiredColumns = Math.Max(1, requiredColumns);
        if (state.DocumentRows.Count != requiredRows ||
            state.Headers.Count != requiredColumns ||
            state.DocumentRows.Any(row => row.Cells.Count != requiredColumns))
        {
            return null;
        }

        int changedCells = 0;
        for (int columnIndex = 0; columnIndex < requiredColumns; columnIndex++)
        {
            string value = columnIndex < table.Headers.Count ? table.Headers[columnIndex] : string.Empty;
            string display = string.IsNullOrWhiteSpace(value) ? $"Column {columnIndex + 1}" : value;
            if (!string.Equals(state.Headers[columnIndex], display, StringComparison.Ordinal))
                state.Headers[columnIndex] = display;
            string? formula = table.Formulas != null && table.Formulas.Count > 0 &&
                              columnIndex < table.Formulas[0].Count
                ? table.Formulas[0][columnIndex]
                : null;
            if (state.DocumentRows[0].Cells[columnIndex].ApplySavedValue(value, formula))
                changedCells++;
        }

        for (int rowIndex = 0; rowIndex < table.Rows.Count; rowIndex++)
        {
            IReadOnlyList<string> values = table.Rows[rowIndex];
            for (int columnIndex = 0; columnIndex < requiredColumns; columnIndex++)
            {
                string value = columnIndex < values.Count ? values[columnIndex] : string.Empty;
                string? formula = table.Formulas != null && rowIndex + 1 < table.Formulas.Count &&
                                  columnIndex < table.Formulas[rowIndex + 1].Count
                    ? table.Formulas[rowIndex + 1][columnIndex]
                    : null;
                if (state.DataRows[rowIndex].Cells[columnIndex].ApplySavedValue(value, formula))
                    changedCells++;
            }
        }

        return changedCells;
    }

    private void RefreshWindowTitle()
    {
        if (string.IsNullOrWhiteSpace(WorkbookPath))
        {
            WindowTitle = "DLDA";
            return;
        }

        DateTime lastEdit = File.Exists(WorkbookPath)
            ? File.GetLastWriteTime(WorkbookPath)
            : DateTime.Now;
        WindowTitle = $"DLDA - {Path.GetFileName(WorkbookPath)} - LastEdit - {lastEdit:dd/MM/yyyy HH:mm}";
    }

    private void UpdateCalculationValue(string sheetName, int rowIndex, int columnIndex, string input)
    {
        var key = (sheetName, rowIndex, columnIndex);
        if (_calculationWorkbook == null ||
            !_calculationWorkbook.TryGetWorksheet(sheetName, out IXLWorksheet? worksheet))
        {
            return;
        }

        try
        {
            IXLCell calculationCell = worksheet.Cell(rowIndex + 2, columnIndex + 1);
            if (input.StartsWith("=", StringComparison.Ordinal) && input.Length > 1)
            {
                calculationCell.FormulaA1 = input[1..].Replace(';', ',');
                _calculationFormulaCells.Add(key);
                return;
            }

            _calculationFormulaCells.Remove(key);
            _pendingFormulaCachedValues.Remove(key);

            string value = input.StartsWith("'", StringComparison.Ordinal) ? input[1..] : input;
            if (TryParseCalculationNumber(value, out double number))
            {
                calculationCell.Value = number;
            }
            else if (bool.TryParse(value, out bool boolean))
            {
                calculationCell.Value = boolean;
            }
            else
            {
                calculationCell.Value = value;
            }
        }
        catch (Exception ex)
        {
            _logger.Warning($"Formula preview failed for {sheetName}!{CellReference(rowIndex, columnIndex)}: {ex.Message}");
        }
    }

    private static bool TryParseCalculationNumber(string value, out double number)
    {
        NumberStyles styles = NumberStyles.Float | NumberStyles.AllowThousands;
        CultureInfo vietnamese = CultureInfo.GetCultureInfo("vi-VN");
        if (value.Contains(',') && !value.Contains('.'))
            return double.TryParse(value, styles, vietnamese, out number);

        if (value.Contains(',') && value.Contains('.'))
        {
            return double.TryParse(value, styles, vietnamese, out number) ||
                   double.TryParse(value, styles, CultureInfo.InvariantCulture, out number);
        }

        return double.TryParse(value, styles, CultureInfo.InvariantCulture, out number) ||
               double.TryParse(value, styles, vietnamese, out number);
    }

    private int RecalculateDirtyFormulaCells()
    {
        if (_calculationWorkbook == null || _calculationFormulaCells.Count == 0)
            return 0;

        var dirtyCells = new List<((string Sheet, int Row, int Column) Key, IXLCell Cell)>();
        foreach ((string sheet, int row, int column) in _calculationFormulaCells)
        {
            if (!_calculationWorkbook.TryGetWorksheet(sheet, out IXLWorksheet? worksheet))
                continue;

            IXLCell cell = worksheet.Cell(row + 2, column + 1);
            if (cell.NeedsRecalculation)
                dirtyCells.Add(((sheet, row, column), cell));
        }

        if (dirtyCells.Count == 0)
            return 0;

        var changedResults = new List<FormulaCalculationResult>();
        foreach (var dirtyCell in dirtyCells)
        {
            (string sheet, int row, int column) = dirtyCell.Key;
            try
            {
                string value = GetCalculationValue(dirtyCell.Cell);
                if (!string.Equals(GetCachedCellValue(sheet, row, column), value,
                        StringComparison.Ordinal))
                {
                    changedResults.Add(new FormulaCalculationResult(
                        sheet,
                        row,
                        column,
                        value));
                }
            }
            catch (Exception ex)
            {
                _logger.Warning(
                    $"Formula preview skipped {sheet}!{CellReference(row, column)}: {ex.Message}");
            }
        }

        ApplyCalculatedFormulaResults(changedResults);
        return changedResults.Count;
    }

    private static string GetCalculationValue(IXLCell cell)
    {
        XLCellValue value = cell.Value;
        if (value.IsError && value.GetError() == XLError.NameNotRecognized)
            throw new NotSupportedException($"The built-in engine does not recognize '{cell.FormulaA1}'.");

        if ((value.IsBlank || value.IsText && value.GetText().Length == 0) &&
            FormulaReturnsZeroForBlank(cell.FormulaA1))
        {
            return "0";
        }

        if (value.IsBoolean)
            return value.GetBoolean().ToString(CultureInfo.InvariantCulture);
        if (value.IsNumber || value.IsDateTime || value.IsTimeSpan)
            return value.GetUnifiedNumber().ToString("R", CultureInfo.InvariantCulture);
        return value.ToString(CultureInfo.InvariantCulture);
    }

    private static bool FormulaReturnsZeroForBlank(string formula)
    {
        string normalized = formula.Trim();
        if (normalized.StartsWith("VLOOKUP(", StringComparison.OrdinalIgnoreCase))
            return true;

        int separator = normalized.LastIndexOf('!');
        string reference = separator >= 0 ? normalized[(separator + 1)..] : normalized;
        reference = reference.Replace("$", string.Empty, StringComparison.Ordinal);
        int letters = reference.TakeWhile(char.IsLetter).Count();
        return letters is >= 1 and <= 3 &&
               reference.Length > letters &&
               reference[letters..].All(char.IsDigit);
    }

    private string GetCachedCellValue(string sheetName, int rowIndex, int columnIndex)
    {
        if (!_sheetTableCache.TryGetValue(sheetName, out WorkbookTableData? table))
            return string.Empty;

        if (rowIndex < 0)
            return columnIndex < table.Headers.Count ? table.Headers[columnIndex] : string.Empty;
        if (rowIndex >= table.Rows.Count)
            return string.Empty;
        return columnIndex < table.Rows[rowIndex].Count ? table.Rows[rowIndex][columnIndex] : string.Empty;
    }

    private string? GetCachedFormula(string sheetName, int rowIndex, int columnIndex)
    {
        if (!_sheetTableCache.TryGetValue(sheetName, out WorkbookTableData? table) || table.Formulas == null)
            return null;

        int formulaRow = rowIndex + 1;
        return formulaRow >= 0 && formulaRow < table.Formulas.Count &&
               columnIndex >= 0 && columnIndex < table.Formulas[formulaRow].Count
            ? table.Formulas[formulaRow][columnIndex]
            : null;
    }

    private void ApplyCalculatedFormulaResults(IReadOnlyList<FormulaCalculationResult> results)
    {
        foreach (IGrouping<string, FormulaCalculationResult> sheetResults in results.GroupBy(
                     result => result.Sheet,
                     StringComparer.OrdinalIgnoreCase))
        {
            if (!_sheetTableCache.TryGetValue(sheetResults.Key, out WorkbookTableData? table))
                continue;

            List<string> headers = table.Headers.ToList();
            List<IReadOnlyList<string>> rows = table.Rows.ToList();
            var changedRows = new Dictionary<int, List<string>>();
            foreach (FormulaCalculationResult result in sheetResults)
            {
                if (result.Row < 0)
                {
                    EnsureListSize(headers, result.Column + 1, string.Empty);
                    headers[result.Column] = result.Value;
                }
                else
                {
                    if (!changedRows.TryGetValue(result.Row, out List<string>? changedRow))
                    {
                        EnsureListSize<IReadOnlyList<string>>(rows, result.Row + 1, []);
                        changedRow = rows[result.Row].ToList();
                        changedRows[result.Row] = changedRow;
                    }

                    EnsureListSize(changedRow, result.Column + 1, string.Empty);
                    changedRow[result.Column] = result.Value;
                }

                GetDocumentCell(result.Sheet, result.Row, result.Column)
                    ?.SetCalculatedValue(result.Value, result.Value);
                _pendingFormulaCachedValues[(result.Sheet, result.Row, result.Column)] = result.Value;
            }

            foreach ((int rowIndex, List<string> changedRow) in changedRows)
                rows[rowIndex] = changedRow;
            StoreCachedTable(table with { Headers = headers, Rows = rows });
        }
    }

    private SpreadsheetCellViewModel? GetDocumentCell(int rowIndex, int columnIndex)
        => GetDocumentCell(_activeTableData?.Name, rowIndex, columnIndex);

    private SpreadsheetCellViewModel? GetDocumentCell(
        string? sheetName,
        int rowIndex,
        int columnIndex)
    {
        if (string.IsNullOrWhiteSpace(sheetName) ||
            !_sheetGridCache.TryGetValue(sheetName, out SpreadsheetGridState? state))
        {
            return null;
        }

        int documentRow = rowIndex + 1;
        return documentRow >= 0 && documentRow < state.DocumentRows.Count &&
               columnIndex >= 0 && columnIndex < state.DocumentRows[documentRow].Cells.Count
            ? state.DocumentRows[documentRow].Cells[columnIndex]
            : null;
    }

    public double? GetActiveColumnWidth(int columnIndex)
        => columnIndex >= 0 && columnIndex < _activeColumnWidths.Count
            ? _activeColumnWidths[columnIndex]
            : null;

    public void UpdateNativeColumnWidths(IReadOnlyList<double?> widths)
    {
        if (_activeTableData == null || widths.Count == 0)
            return;

        bool changed = widths.Count != _activeColumnWidths.Count;
        if (!changed)
        {
            for (int index = 0; index < widths.Count; index++)
            {
                double left = widths[index] ?? 0;
                double right = _activeColumnWidths[index] ?? 0;
                if (Math.Abs(left - right) > 0.5)
                {
                    changed = true;
                    break;
                }
            }
        }

        if (!changed)
            return;

        _activeColumnWidths = widths.ToList();
        string sheetName = _activeTableData.Name;
        _dirtyLayoutSheets.Add(sheetName);
        StoreCachedTable(_activeTableData with { ColumnWidths = _activeColumnWidths });
        IsWorkbookDirty = true;
        HasUnsavedSourceChanges = true;
        StatusMessage = "Column widths changed";
    }

    public void ApplyNativeCellFormat(SpreadsheetCellViewModel? cell, WorkbookCellFormatEdit edit)
    {
        if (cell == null || _activeTableData == null)
            return;

        string sheetName = _activeTableData.Name;
        cell.ApplyFormat(edit);
        _pendingCellFormats[(sheetName, cell.RowIndex, cell.ColumnIndex)] = cell.Format;
        UpdateCachedCellFormat(sheetName, cell.RowIndex, cell.ColumnIndex, cell.Format);
        IsWorkbookDirty = true;
        HasUnsavedSourceChanges = true;
        StatusMessage = $"Formatted {CellReference(cell.RowIndex, cell.ColumnIndex)}";
    }

    public void ApplyNativeCellFormatSnapshot(
        SpreadsheetCellViewModel? cell,
        WorkbookCellFormat format)
    {
        if (cell == null || _activeTableData == null)
            return;

        string sheetName = _activeTableData.Name;
        cell.ReplaceFormat(format);
        _pendingCellFormats[(sheetName, cell.RowIndex, cell.ColumnIndex)] = format;
        UpdateCachedCellFormat(sheetName, cell.RowIndex, cell.ColumnIndex, format);
        if (_nativeBatchEditDepth > 0)
        {
            _nativeBatchChanged = true;
            IsWorkbookDirty = true;
            HasUnsavedSourceChanges = true;
            return;
        }
        IsWorkbookDirty = true;
        HasUnsavedSourceChanges = true;
        StatusMessage = $"Formatted {CellReference(cell.RowIndex, cell.ColumnIndex)}";
    }

    public void BeginNativeBatchEdit()
        => _nativeBatchEditDepth++;

    public void EndNativeBatchEdit()
    {
        if (_nativeBatchEditDepth == 0)
            return;

        _nativeBatchEditDepth--;
        if (_nativeBatchEditDepth > 0 || !_nativeBatchChanged)
            return;

        _nativeBatchChanged = false;
        int recalculated = RecalculateDirtyFormulaCells();
        IsWorkbookDirty = true;
        HasUnsavedSourceChanges = true;
        StatusMessage = recalculated > 0
            ? $"Pasted spreadsheet range; recalculated {recalculated} formula cell(s)"
            : "Pasted spreadsheet range";
    }

    private static WorkbookCellFormatEdit ToAbsoluteFormatEdit(
        string sheetName,
        string cellReference,
        WorkbookCellFormat format)
        => new(
            sheetName,
            cellReference,
            format.FontName,
            format.FontSize,
            format.FontColor,
            format.FillColor,
            format.HorizontalAlignment,
            Bold: format.Bold,
            Italic: format.Italic,
            Underline: format.Underline,
            WrapText: format.WrapText,
            NumberFormat: format.NumberFormat,
            VerticalAlignment: format.VerticalAlignment,
            Strike: format.Strike);

    private static string CellReference(int zeroBasedDataRow, int zeroBasedColumn)
        => $"{ColumnName(zeroBasedColumn)}{zeroBasedDataRow + 2}";

    private static string ColumnName(int zeroBasedColumn)
    {
        int value = zeroBasedColumn + 1;
        string result = string.Empty;
        while (value > 0)
        {
            value--;
            result = (char)('A' + value % 26) + result;
            value /= 26;
        }

        return result;
    }

    private static WorkbookSheetData BuildSheetData(WorkbookTableData table)
    {
        var values = new List<KeyValuePair<string, IReadOnlyList<string>>>();
        foreach (IReadOnlyList<string> row in table.Rows)
        {
            if (row.Count == 0 || string.IsNullOrWhiteSpace(row[0]))
                continue;

            values.Add(new KeyValuePair<string, IReadOnlyList<string>>(row[0], row.Skip(1).ToList()));
        }

        return new WorkbookSheetData(table.Name, table.Headers, table.Rows, new FieldValueMap(values));
    }

    private void OfficeBridge_WorkbookSaveRequested(object? sender, BridgeWorkbookSaveRequestedEventArgs e)
    {
        try
        {
            BridgeWorkbookSnapshot workbook = e.Workbook;
            if (string.IsNullOrWhiteSpace(workbook.WorkbookPath) || string.IsNullOrWhiteSpace(workbook.SheetName))
            {
                StatusMessage = "Bridge save ignored: workbook is missing.";
                return;
            }

            IReadOnlyList<BridgeSheetSnapshot> sheets = workbook.Sheets is { Count: > 0 }
                ? workbook.Sheets
                : [new BridgeSheetSnapshot(
                    workbook.SheetName,
                    workbook.Headers,
                    workbook.Rows,
                    workbook.Formulas,
                    workbook.CellFormats,
                    workbook.ColumnWidths,
                    workbook.RowHeights)];

            IReadOnlyList<WorkbookTableData> tables = sheets
                .Where(sheet => !string.IsNullOrWhiteSpace(sheet.Name))
                .Select(sheet => new WorkbookTableData(
                    sheet.Name,
                    sheet.Headers,
                    sheet.Rows,
                    sheet.Formulas,
                    sheet.CellFormats,
                    sheet.ColumnWidths,
                    sheet.RowHeights))
                .ToList();
            string workbookPath = ResolveActiveWorkbookSavePath(workbook.WorkbookPath);
            _workbookReader.SaveTables(workbookPath, tables);
            foreach (WorkbookTableData table in tables)
            {
                _sheetTableCache[table.Name] = table;
                _sheetGridCache.Remove(table.Name);
            }
            IsWorkbookDirty = false;
            StatusMessage = $"Saved workbook from web spreadsheet: {Path.GetFileName(workbookPath)}";
        }
        catch (Exception ex)
        {
            _logger.Error("Could not save workbook from web spreadsheet.", ex);
            StatusMessage = $"Bridge save error: {ex.Message}";
        }
    }

    private void PublishWorkbookToBridge(WorkbookTableData table)
    {
        if (_platformServices.OfficeBridge == null || string.IsNullOrWhiteSpace(WorkbookPath))
            return;

        BridgeWorkbookSnapshot snapshot = BuildBridgeWorkbookSnapshot(table);
        _platformServices.OfficeBridge.PublishWorkbook(snapshot);
        _spreadsheetReloadPending = true;
        BridgeStatusMessage = _platformServices.OfficeBridge.StatusDescription;
        SpreadsheetWorkbookPublished?.Invoke(this, EventArgs.Empty);
    }

    private BridgeWorkbookSnapshot BuildBridgeWorkbookSnapshot(WorkbookTableData? activeOverride = null)
    {
        List<WorkbookTableData> tables;
        if (SheetNames.Count > 0 && SheetNames.All(name => _sheetTableCache.ContainsKey(name)))
        {
            tables = SheetNames.Select(name => _sheetTableCache[name]).ToList();
        }
        else
        {
            tables = _workbookReader.ReadTables(ActiveWorkbookPath).ToList();
            _sheetTableCache.Clear();
            foreach (WorkbookTableData table in tables)
                _sheetTableCache[table.Name] = table;
        }

        if (activeOverride != null)
        {
            int overrideIndex = tables.FindIndex(table =>
                string.Equals(table.Name, activeOverride.Name, StringComparison.OrdinalIgnoreCase));
            if (overrideIndex >= 0)
                tables[overrideIndex] = activeOverride;
            else
                tables.Add(activeOverride);
            _sheetTableCache[activeOverride.Name] = activeOverride;
        }

        List<BridgeSheetSnapshot> sheets = tables
            .Select(table => new BridgeSheetSnapshot(
                table.Name,
                table.Headers,
                table.Rows,
                table.Formulas,
                table.CellFormats,
                table.ColumnWidths,
                table.RowHeights))
            .ToList();

        BridgeSheetSnapshot active = sheets.FirstOrDefault(sheet =>
                                         string.Equals(sheet.Name, SelectedSheet, StringComparison.OrdinalIgnoreCase))
                                     ?? sheets.FirstOrDefault()
                                     ?? new BridgeSheetSnapshot("Sheet1", ["Field", "Value"], []);

        return new BridgeWorkbookSnapshot(
            ActiveWorkbookPath,
            active.Name,
            active.Headers,
            active.Rows,
            sheets,
            active.Formulas,
            active.CellFormats,
            active.ColumnWidths,
            active.RowHeights);
    }

    private void RefreshWorkbookSheetList(bool preserveSelected)
        => RefreshWorkbookSheetList(_workbookReader.GetSheetNames(ActiveWorkbookPath), preserveSelected);

    private void RefreshWorkbookSheetList(
        IEnumerable<string> sheetNames,
        bool preserveSelected)
    {
        string? previous = preserveSelected ? SelectedSheet : null;
        IReadOnlyList<string> names = sheetNames
            .Where(name => !string.IsNullOrWhiteSpace(name))
            .Distinct(StringComparer.OrdinalIgnoreCase)
            .ToList();

        SheetNames.Clear();
        foreach (string name in names)
            SheetNames.Add(name);

        string? next = !string.IsNullOrWhiteSpace(previous) &&
                       SheetNames.Any(name => string.Equals(name, previous, StringComparison.OrdinalIgnoreCase))
            ? previous
            : SheetNames.FirstOrDefault();

        SelectedSheet = next;
        _documentSheetName = preserveSelected
            ? SheetNames.FirstOrDefault(name =>
                  name.Equals(_documentSheetName, StringComparison.OrdinalIgnoreCase))
              ?? SheetNames.FirstOrDefault(name => name.Equals("TTC", StringComparison.OrdinalIgnoreCase))
              ?? next
            : SheetNames.FirstOrDefault(name => name.Equals("TTC", StringComparison.OrdinalIgnoreCase))
              ?? next;

        RefreshSheetButtons();
        OnPropertyChanged(nameof(PreferredDocumentSheet));
    }

    private void RefreshSheetButtons()
    {
        SheetButtons.Clear();
        DocumentSheetButtons.Clear();
        foreach (string name in SheetNames)
        {
            SheetButtons.Add(new SheetButtonViewModel(name));
            DocumentSheetButtons.Add(new SheetButtonViewModel(name));
        }

        UpdateSheetButtonSelection();
        UpdateDocumentSheetButtonSelection();
    }

    private void UpdateSheetButtonSelection()
    {
        foreach (SheetButtonViewModel button in SheetButtons)
            button.IsSelected = string.Equals(button.Name, SelectedSheet, StringComparison.OrdinalIgnoreCase);
    }

    private void UpdateDocumentSheetButtonSelection()
    {
        foreach (SheetButtonViewModel button in DocumentSheetButtons)
            button.IsSelected = string.Equals(
                button.Name,
                PreferredDocumentSheet,
                StringComparison.OrdinalIgnoreCase);
    }

    private void OpenOrActivateWordDocument(string path)
    {
        if (_platformServices.WordIntegration is IWordDocumentLinker linker && linker.SupportsLinkedDocuments)
        {
            linker.OpenOrActivateDocument(path);
            return;
        }

        _platformServices.OfficeBridge?.OpenWordDocument(path);
    }

    private void CaptureWordUpdateFailures(DocumentUpdateResult result)
    {
        _failedWordFieldNames.Clear();
        foreach (FieldUpdateResult field in result.Results.Where(item => !item.Updated))
        {
            if (!string.IsNullOrWhiteSpace(field.Field.Name))
                _failedWordFieldNames.Add(field.Field.Name);
        }

        foreach (WordFieldRowViewModel row in WordFields)
            row.HasUpdateError = _failedWordFieldNames.Contains(row.Name);
    }

    private void PublishBridgeContext()
    {
        _platformServices.OfficeBridge?.PublishContext(new BridgeAppContext(
            WorkbookPath,
            WordPath,
            OutputPath,
            SelectedSheet));
        if (_platformServices.OfficeBridge != null)
            BridgeStatusMessage = _platformServices.OfficeBridge.StatusDescription;
    }

    private void AddRecent(string path)
    {
        if (string.IsNullOrWhiteSpace(path))
            return;

        string existing = RecentFiles.FirstOrDefault(x => string.Equals(x, path, StringComparison.OrdinalIgnoreCase)) ?? string.Empty;
        if (!string.IsNullOrEmpty(existing))
            RecentFiles.Remove(existing);

        RecentFiles.Insert(0, path);
        while (RecentFiles.Count > 10)
            RecentFiles.RemoveAt(RecentFiles.Count - 1);
    }

    private void RefreshWordDocuments(string? folderPath)
    {
        if (string.IsNullOrWhiteSpace(folderPath) || !Directory.Exists(folderPath))
            return;

        WordFolderPath = Path.GetFullPath(folderPath);

        _loadingWordDocuments = true;
        try
        {
            WordDocuments.Clear();
            foreach (string path in Directory.EnumerateFiles(folderPath)
                         .Where(IsSupportedWordPath)
                         .OrderBy(path => Path.GetFileName(path), StringComparer.OrdinalIgnoreCase))
            {
                WordDocuments.Add(new WordDocumentOption(Path.GetFileName(path), path));
            }

            WordDocumentOption? selected = WordDocuments.FirstOrDefault(item =>
                string.Equals(item.FullPath, WordPath, StringComparison.OrdinalIgnoreCase));

            SelectedWordDocument = selected ?? WordDocuments.FirstOrDefault();
        }
        finally
        {
            _loadingWordDocuments = false;
        }
    }

    private void SelectWordDocument(string fullPath)
    {
        WordDocumentOption? existing = WordDocuments.FirstOrDefault(item =>
            string.Equals(item.FullPath, fullPath, StringComparison.OrdinalIgnoreCase));

        if (existing != null)
        {
            SetSelectedWordDocumentWithoutActivation(existing);
            return;
        }

        string? folderPath = Path.GetDirectoryName(fullPath);
        RefreshWordDocuments(folderPath);
        SetSelectedWordDocumentWithoutActivation(WordDocuments.FirstOrDefault(item =>
            string.Equals(item.FullPath, fullPath, StringComparison.OrdinalIgnoreCase)));
    }

    private void SetSelectedWordDocumentWithoutActivation(WordDocumentOption? document)
    {
        bool wasLoading = _loadingWordDocuments;
        _loadingWordDocuments = true;
        try
        {
            SelectedWordDocument = document;
        }
        finally
        {
            _loadingWordDocuments = wasLoading;
        }
    }

    private static bool IsSupportedWordPath(string path)
    {
        string fileName = Path.GetFileName(path);
        if (fileName.StartsWith("~$", StringComparison.Ordinal))
            return false;

        string extension = Path.GetExtension(path);
        return extension.Equals(".docx", StringComparison.OrdinalIgnoreCase) ||
               extension.Equals(".doc", StringComparison.OrdinalIgnoreCase);
    }

    private static string GetCellValue(SpreadsheetRowViewModel row, int columnIndex)
        => columnIndex >= 0 && columnIndex < row.Cells.Count
            ? row.Cells[columnIndex].Value
            : string.Empty;

    private static string BuildDefaultOutputPath(string sourcePath)
    {
        string directory = Path.GetDirectoryName(sourcePath) ?? Environment.CurrentDirectory;
        string fileName = Path.GetFileNameWithoutExtension(sourcePath);
        return Path.Combine(directory, $"{fileName}_updated.docx");
    }

    private static bool PathsAreSame(string left, string right)
        => string.Equals(Path.GetFullPath(left), Path.GetFullPath(right), StringComparison.OrdinalIgnoreCase);

    private static string ResolveExistingFile(string path)
    {
        if (string.IsNullOrWhiteSpace(path))
            throw new ArgumentException("File path is required.", nameof(path));

        string fullPath = Path.GetFullPath(path);
        if (!File.Exists(fullPath))
            throw new FileNotFoundException("File was not found.", fullPath);

        return fullPath;
    }

    private void EnsureWordDocumentSupported(string path)
    {
        if (_platformServices.WordIntegration is IWordFieldReader fieldReader && fieldReader.CanReadDocument(path))
            return;

        throw new NotSupportedException($"Word file type '{Path.GetExtension(path)}' is not supported on this platform.");
    }

    private sealed record SpreadsheetGridState(
        ObservableCollection<string> Headers,
        ObservableCollection<SpreadsheetRowViewModel> DataRows,
        ObservableCollection<SpreadsheetRowViewModel> DocumentRows);

    private sealed record WorkbookSaveBatch(
        string WorkbookPath,
        IReadOnlyList<KeyValuePair<(string Sheet, int Row, int Column), string>> Inputs,
        IReadOnlyList<KeyValuePair<(string Sheet, int Row, int Column), string>> FormulaCaches,
        IReadOnlyList<KeyValuePair<(string Sheet, int Row, int Column), WorkbookCellFormat>> Formats,
        IReadOnlyDictionary<string, WorkbookTableData> LayoutTables,
        IReadOnlySet<string> FreezeSheets,
        IReadOnlyList<WorkbookCellEdit> CellEdits,
        IReadOnlyList<WorkbookCellFormatEdit> FormatEdits,
        IReadOnlyList<WorkbookSheetLayoutEdit> LayoutEdits);

    private sealed record FormulaCalculationResult(
        string Sheet,
        int Row,
        int Column,
        string Value);
}

public sealed record SheetRowViewModel(string FieldName, string PrimaryValue, string ExtraValues);

public sealed partial class WordFieldRowViewModel : ObservableObject
{
    public WordFieldRowViewModel(EditableWordField field)
    {
        Index = field.Index;
        _name = field.Name;
        _format = MergeFieldFormat.Normalize(field.Format);
        Location = field.Location ?? string.Empty;
        RawCode = field.RawCode;
        ResultText = field.ResultText ?? string.Empty;
    }

    public int Index { get; }

    public int DisplayNumber => Index + 1;

    [ObservableProperty]
    private string _name;

    [ObservableProperty]
    private string _format;

    public string Location { get; }

    public string RawCode { get; }

    public string ResultText { get; }

    [ObservableProperty]
    private bool _hasUpdateError;

    public string ErrorBackground => HasUpdateError ? "#FECACA" : "Transparent";

    partial void OnHasUpdateErrorChanged(bool value)
        => OnPropertyChanged(nameof(ErrorBackground));
}

public sealed record WordDocumentOption(string Name, string FullPath);

public sealed record WordSectionOption(int Index, string Name);

public sealed record WordFieldColorOption(string Name, string Hex);

public sealed partial class SpreadsheetRowViewModel : ObservableObject
{
    private readonly Action<int, double> _heightChanged;
    private readonly List<SpreadsheetCellViewModel> _cells;
    private bool _applyingHeight;

    public SpreadsheetRowViewModel(
        int number,
        IReadOnlyList<SpreadsheetCellViewModel> cells,
        double height,
        Action<int, double> heightChanged)
    {
        Number = number;
        _cells = cells.ToList();
        _height = height;
        _heightChanged = heightChanged;
    }

    public int Number { get; }

    public IReadOnlyList<SpreadsheetCellViewModel> Cells => _cells;

    public void AddCell(SpreadsheetCellViewModel cell)
        => _cells.Add(cell);

    [ObservableProperty]
    private double _height;

    partial void OnHeightChanged(double value)
    {
        if (!_applyingHeight)
            _heightChanged(Number - 1, value);
    }

    public void ApplyHeight(double value)
    {
        _applyingHeight = true;
        try
        {
            Height = value;
        }
        finally
        {
            _applyingHeight = false;
        }
    }
}

public sealed partial class SheetButtonViewModel : ObservableObject
{
    public SheetButtonViewModel(string name)
        => Name = name;

    public string Name { get; }

    [ObservableProperty]
    private bool _isSelected;
}

public sealed partial class SpreadsheetCellViewModel : ObservableObject
{
    private readonly Action<int, int, string> _changed;
    private string _value;
    private string? _formula;
    private string? _calculatedRawValue;
    private bool _isMainSelected;

    public SpreadsheetCellViewModel(
        int rowIndex,
        int columnIndex,
        string value,
        string? formula,
        WorkbookCellFormat format,
        Action<int, int, string> changed)
    {
        RowIndex = rowIndex;
        ColumnIndex = columnIndex;
        _value = value;
        _formula = string.IsNullOrWhiteSpace(formula) ? null : formula.TrimStart('=');
        Format = format;
        _changed = changed;
    }

    public int RowIndex { get; }

    public int ColumnIndex { get; }

    public string Value
    {
        get => _value;
        set => Input = value;
    }

    public string? Formula
    {
        get => _formula;
        private set => SetProperty(ref _formula, value);
    }

    public string Input
    {
        get => string.IsNullOrWhiteSpace(Formula) ? Value : $"={Formula}";
        set
        {
            string input = value ?? string.Empty;
            if (string.Equals(Input, input, StringComparison.Ordinal))
                return;

            if (input.StartsWith('=') && input.Length > 1)
            {
                _calculatedRawValue = null;
                Formula = input[1..];
            }
            else
            {
                _calculatedRawValue = null;
                Formula = null;
                SetProperty(ref _value, input.StartsWith('\'') ? input[1..] : input, nameof(Value));
            }

            OnPropertyChanged(nameof(Input));
            OnPropertyChanged(nameof(DisplayValue));
            _changed(RowIndex, ColumnIndex, input);
        }
    }

    public string DisplayValue => Value;

    public string? CalculatedRawValue => _calculatedRawValue;

    public bool IsMainSelected
    {
        get => _isMainSelected;
        set
        {
            if (!SetProperty(ref _isMainSelected, value))
                return;

            OnPropertyChanged(nameof(MainBackgroundColor));
            OnPropertyChanged(nameof(MainBorderBrush));
            OnPropertyChanged(nameof(MainBorderThickness));
        }
    }

    public string MainBackgroundColor => IsMainSelected ? "#DBEAFE" : BackgroundColor;

    public string MainBorderBrush => IsMainSelected ? "#2563EB" : "#CBD5E1";

    public Thickness MainBorderThickness => IsMainSelected ? new Thickness(2) : new Thickness(1);

    public bool ApplySavedValue(string value, string? formula)
    {
        string? normalizedFormula = string.IsNullOrWhiteSpace(formula) ? null : formula.TrimStart('=');
        bool formulaChanged = !string.Equals(_formula, normalizedFormula, StringComparison.Ordinal);
        bool valueChanged = !string.Equals(_value, value ?? string.Empty, StringComparison.Ordinal);
        if (!formulaChanged && !valueChanged)
            return false;

        _formula = normalizedFormula;
        _value = value ?? string.Empty;
        _calculatedRawValue = null;
        if (formulaChanged)
            OnPropertyChanged(nameof(Formula));
        if (valueChanged)
            OnPropertyChanged(nameof(Value));
        OnPropertyChanged(nameof(Input));
        OnPropertyChanged(nameof(DisplayValue));
        return true;
    }

    public void SetCalculatedValue(string value, string? rawValue = null)
    {
        _calculatedRawValue = rawValue;
        if (SetProperty(ref _value, value ?? string.Empty, nameof(Value)))
            OnPropertyChanged(nameof(DisplayValue));
    }

    public WorkbookCellFormat Format { get; private set; }

    public string FontFamilyName => string.IsNullOrWhiteSpace(Format.FontName) ? "Arial" : Format.FontName;

    public double FontSizeValue => Format.FontSize is > 0 ? Format.FontSize.Value : 11;

    public string ForegroundColor => string.IsNullOrWhiteSpace(Format.FontColor) ? "#0F172A" : Format.FontColor;

    public string BackgroundColor => string.IsNullOrWhiteSpace(Format.FillColor) ? "#FFFFFF" : Format.FillColor;

    public FontWeight FontWeightValue => Format.Bold ? FontWeight.Bold : FontWeight.Normal;

    public FontStyle FontStyleValue => Format.Italic ? FontStyle.Italic : FontStyle.Normal;

    public TextDecorationCollection? TextDecorationsValue => Format.Underline ? TextDecorations.Underline : null;

    public TextAlignment TextAlignmentValue => Format.HorizontalAlignment?.ToLowerInvariant() switch
    {
        "center" => TextAlignment.Center,
        "right" => TextAlignment.Right,
        _ => TextAlignment.Left
    };

    public TextWrapping TextWrappingValue => Format.WrapText ? TextWrapping.Wrap : TextWrapping.NoWrap;

    public void ApplyFormat(WorkbookCellFormatEdit edit)
    {
        Format = Format with
        {
            FontName = string.IsNullOrWhiteSpace(edit.FontName) ? Format.FontName : edit.FontName,
            FontSize = edit.FontSize ?? Format.FontSize,
            FontColor = string.IsNullOrWhiteSpace(edit.FontColor) ? Format.FontColor : edit.FontColor,
            FillColor = string.IsNullOrWhiteSpace(edit.FillColor) ? Format.FillColor : edit.FillColor,
            HorizontalAlignment = string.IsNullOrWhiteSpace(edit.HorizontalAlignment)
                ? Format.HorizontalAlignment
                : edit.HorizontalAlignment.Trim().ToLowerInvariant(),
            VerticalAlignment = string.IsNullOrWhiteSpace(edit.VerticalAlignment)
                ? Format.VerticalAlignment
                : edit.VerticalAlignment.Trim().ToLowerInvariant(),
            NumberFormat = string.IsNullOrWhiteSpace(edit.NumberFormat)
                ? Format.NumberFormat
                : edit.NumberFormat,
            Bold = edit.Bold ?? (edit.ToggleBold ? !Format.Bold : Format.Bold),
            Italic = edit.Italic ?? (edit.ToggleItalic ? !Format.Italic : Format.Italic),
            Underline = edit.Underline ?? (edit.ToggleUnderline ? !Format.Underline : Format.Underline),
            Strike = edit.Strike ?? (edit.ToggleStrike ? !Format.Strike : Format.Strike),
            WrapText = edit.WrapText ?? (edit.ToggleWrapText ? !Format.WrapText : Format.WrapText)
        };

        OnPropertyChanged(nameof(Format));
        OnPropertyChanged(nameof(FontFamilyName));
        OnPropertyChanged(nameof(FontSizeValue));
        OnPropertyChanged(nameof(ForegroundColor));
        OnPropertyChanged(nameof(BackgroundColor));
        OnPropertyChanged(nameof(MainBackgroundColor));
        OnPropertyChanged(nameof(FontWeightValue));
        OnPropertyChanged(nameof(FontStyleValue));
        OnPropertyChanged(nameof(TextDecorationsValue));
        OnPropertyChanged(nameof(TextAlignmentValue));
        OnPropertyChanged(nameof(TextWrappingValue));
    }

    public void ReplaceFormat(WorkbookCellFormat format)
    {
        Format = format;
        OnPropertyChanged(nameof(Format));
        OnPropertyChanged(nameof(FontFamilyName));
        OnPropertyChanged(nameof(FontSizeValue));
        OnPropertyChanged(nameof(ForegroundColor));
        OnPropertyChanged(nameof(BackgroundColor));
        OnPropertyChanged(nameof(MainBackgroundColor));
        OnPropertyChanged(nameof(FontWeightValue));
        OnPropertyChanged(nameof(FontStyleValue));
        OnPropertyChanged(nameof(TextDecorationsValue));
        OnPropertyChanged(nameof(TextAlignmentValue));
        OnPropertyChanged(nameof(TextWrappingValue));
    }
}
