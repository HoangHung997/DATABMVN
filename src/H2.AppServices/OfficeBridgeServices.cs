using H2.Core;
using H2.Documents;

namespace H2.AppServices;

public interface IOfficeBridgeService : IDisposable
{
    string Name { get; }

    bool IsRunning { get; }

    Uri? BaseUri { get; }

    Uri? SpreadsheetUri { get; }

    Uri? WordTaskPaneUri { get; }

    int ConnectedWordClients { get; }

    string StatusDescription { get; }

    event EventHandler<BridgeWorkbookSaveRequestedEventArgs>? WorkbookSaveRequested;

    void Start();

    void PublishWorkbook(BridgeWorkbookSnapshot workbook);

    void PublishContext(BridgeAppContext context);

    void OpenWordDocument(string path);

    Task SendWordCommandAsync(BridgeWordCommand command, CancellationToken cancellationToken = default);

    Task<BridgeWordCommandResult> SendWordCommandForResultAsync(
        BridgeWordCommand command,
        CancellationToken cancellationToken = default);
}

public sealed record BridgeAppContext(
    string? WorkbookPath,
    string? WordPath,
    string? OutputPath,
    string? SelectedSheet);

public sealed record BridgeWorkbookSnapshot(
    string WorkbookPath,
    string SheetName,
    IReadOnlyList<string> Headers,
    IReadOnlyList<IReadOnlyList<string>> Rows,
    IReadOnlyList<BridgeSheetSnapshot>? Sheets = null,
    IReadOnlyList<IReadOnlyList<string?>>? Formulas = null,
    IReadOnlyList<IReadOnlyList<WorkbookCellFormat?>>? CellFormats = null,
    IReadOnlyList<double?>? ColumnWidths = null,
    IReadOnlyList<double?>? RowHeights = null);

public sealed record BridgeSheetSnapshot(
    string Name,
    IReadOnlyList<string> Headers,
    IReadOnlyList<IReadOnlyList<string>> Rows,
    IReadOnlyList<IReadOnlyList<string?>>? Formulas = null,
    IReadOnlyList<IReadOnlyList<WorkbookCellFormat?>>? CellFormats = null,
    IReadOnlyList<double?>? ColumnWidths = null,
    IReadOnlyList<double?>? RowHeights = null);

public sealed class BridgeWorkbookSaveRequestedEventArgs : EventArgs
{
    public BridgeWorkbookSaveRequestedEventArgs(BridgeWorkbookSnapshot workbook)
        => Workbook = workbook;

    public BridgeWorkbookSnapshot Workbook { get; }
}

public sealed record BridgeWordCommand(
    string Type,
    string? FieldCode = null,
    string? DisplayText = null,
    string? SourcePath = null,
    string? DestinationPath = null,
    string? Message = null,
    string? ResultColorHex = null,
    IReadOnlyDictionary<string, IReadOnlyList<string>>? FieldValues = null,
    int? FieldIndex = null,
    string? FieldName = null,
    string? FieldFormat = null,
    int? SectionIndex = null,
    IReadOnlyList<FieldNameMapping>? FieldNameMappings = null);

public sealed record BridgeWordCommandResult(
    int TotalFields,
    int UpdatedFields,
    IReadOnlyList<BridgeWordFieldResult> Results,
    string? Message = null,
    IReadOnlyList<BridgeWordSectionResult>? Sections = null);

public sealed record BridgeWordFieldResult(
    string Name,
    bool Updated,
    string? NewValue,
    string? Error,
    int? Index = null,
    string? Format = null,
    string? Location = null,
    bool Selected = false,
    string? RawCode = null,
    string? ResultText = null);

public sealed record BridgeWordSectionResult(int Index, string Name);

public sealed class OfficeJsWordBridgeIntegration : IWordDocumentIntegration, IWordFieldInserter, IProgressWordDocumentLinker, IWordFieldColorizer, IWordFieldMaintenance, IWordFieldEditor, IWordNavigation
{
    private readonly IWordDocumentIntegration _fallback;
    private readonly IOfficeBridgeService _bridge;
    private string? _linkedDocumentPath;

    public OfficeJsWordBridgeIntegration(IWordDocumentIntegration fallback, IOfficeBridgeService bridge)
    {
        _fallback = fallback;
        _bridge = bridge;
    }

    public string Name => $"{_fallback.Name} + Word Office.js Bridge";

    public bool SupportsLiveDocumentUpdates => true;

    public bool SupportsMergeFieldInsertion => _bridge.IsRunning;

    public bool SupportsLinkedDocuments => _bridge.IsRunning;

    public bool SupportsFieldColoring => _bridge.IsRunning;

    public bool SupportsFieldMaintenance => _bridge.IsRunning;

    public bool SupportsFieldEditing => _bridge.IsRunning;

    public bool SupportsWordNavigation => _bridge.IsRunning;

    public bool CanReadDocument(string path)
        => _fallback.CanReadDocument(path) || IsWordDocument(path);

    public IReadOnlyList<MergeField> ReadFields(string path)
        => _fallback.CanReadDocument(path)
            ? _fallback.ReadFields(path)
            : [];

    public DocumentUpdateResult UpdateDocument(string sourcePath, string destinationPath, FieldValueMap values)
    {
        DocumentUpdateResult result = _fallback.UpdateDocument(sourcePath, destinationPath, values);

        _ = _bridge.SendWordCommandAsync(new BridgeWordCommand(
            "documentUpdated",
            SourcePath: sourcePath,
            DestinationPath: destinationPath,
            Message: $"{result.UpdatedFields}/{result.TotalFields} fields updated."));

        return result;
    }

    public void InsertMergeField(string fieldCode, string? displayText, string? resultColorHex = null)
    {
        _bridge.SendWordCommandAsync(new BridgeWordCommand(
                "insertMergeField",
                FieldCode: fieldCode,
                DisplayText: displayText,
                SourcePath: _linkedDocumentPath,
                ResultColorHex: resultColorHex))
            .GetAwaiter()
            .GetResult();
    }

    public void OpenOrActivateDocument(string path)
    {
        _linkedDocumentPath = Path.GetFullPath(path);
        _bridge.OpenWordDocument(path);
    }

    public DocumentUpdateResult UpdateLinkedDocument(string path, FieldValueMap values)
        => UpdateLinkedDocument(path, values, null);

    public DocumentUpdateResult UpdateLinkedDocument(
        string path,
        FieldValueMap values,
        IProgress<WordUpdateProgress>? progress)
    {
        progress?.Report(new WordUpdateProgress(0, 0));
        BridgeWordCommandResult result = _bridge.SendWordCommandForResultAsync(new BridgeWordCommand(
                "updateMergeFields",
                SourcePath: path,
                FieldValues: values.ToDictionaryIncludingAliases()))
            .GetAwaiter()
            .GetResult();

        IReadOnlyList<FieldUpdateResult> fieldResults = result.Results
            .Select(field => new FieldUpdateResult(
                new MergeField(
                    field.Name,
                    MergeFieldFormat.Normalize(field.Format),
                    field.RawCode ?? field.Name,
                    field.Location ?? "Word Office.js"),
                field.Updated,
                field.NewValue,
                field.Error))
            .ToArray();

        progress?.Report(new WordUpdateProgress(result.TotalFields, result.TotalFields));
        return new DocumentUpdateResult(result.TotalFields, result.UpdatedFields, fieldResults);
    }

    public void ApplyFieldColor(string path, string colorHex)
    {
        _linkedDocumentPath = Path.GetFullPath(path);
        _bridge.SendWordCommandForResultAsync(new BridgeWordCommand(
                "applyFieldColor",
                SourcePath: _linkedDocumentPath,
                ResultColorHex: colorHex))
            .GetAwaiter()
            .GetResult();
    }

    public int MigrateLegacyFieldNames(string path, IReadOnlyList<FieldNameMapping> mappings)
    {
        _linkedDocumentPath = Path.GetFullPath(path);
        BridgeWordCommandResult result = _bridge.SendWordCommandForResultAsync(new BridgeWordCommand(
                "migrateLegacyFields",
                SourcePath: _linkedDocumentPath,
                FieldNameMappings: mappings))
            .GetAwaiter()
            .GetResult();
        return result.UpdatedFields;
    }

    public void ToggleFieldCodes(string path)
    {
        _linkedDocumentPath = Path.GetFullPath(path);
        _bridge.SendWordCommandForResultAsync(new BridgeWordCommand(
                "toggleFieldCodes",
                SourcePath: _linkedDocumentPath))
            .GetAwaiter()
            .GetResult();
    }

    public IReadOnlyList<EditableWordField> ReadEditableFields(string path)
    {
        _linkedDocumentPath = Path.GetFullPath(path);
        BridgeWordCommandResult result = _bridge.SendWordCommandForResultAsync(new BridgeWordCommand(
                "getMergeFields",
                SourcePath: _linkedDocumentPath))
            .GetAwaiter()
            .GetResult();

        return result.Results
            .Where(field => field.Index.HasValue && !string.IsNullOrWhiteSpace(field.Name))
            .Select(field => new EditableWordField(
                field.Index!.Value,
                field.Name,
                MergeFieldFormat.Normalize(field.Format),
                field.RawCode ?? field.Name,
                field.Location,
                field.ResultText))
            .ToArray();
    }

    public void UpdateField(string path, int index, string name, string? format)
    {
        _linkedDocumentPath = Path.GetFullPath(path);
        _bridge.SendWordCommandForResultAsync(new BridgeWordCommand(
                "updateMergeField",
                SourcePath: _linkedDocumentPath,
                FieldIndex: index,
                FieldName: name,
                FieldFormat: MergeFieldFormat.Normalize(format)))
            .GetAwaiter()
            .GetResult();
    }

    public WordFieldSelection? GetSelectedField(string path)
    {
        _linkedDocumentPath = Path.GetFullPath(path);
        BridgeWordCommandResult result = _bridge.SendWordCommandForResultAsync(new BridgeWordCommand(
                "getSelectedMergeField",
                SourcePath: _linkedDocumentPath))
            .GetAwaiter()
            .GetResult();
        BridgeWordFieldResult? field = result.Results.FirstOrDefault(item => item.Selected);
        return field == null
            ? null
            : new WordFieldSelection(
                field.Index,
                field.Name,
                MergeFieldFormat.Normalize(field.Format),
                field.Location,
                field.ResultText);
    }

    public IReadOnlyList<WordSectionInfo> ReadSections(string path)
    {
        _linkedDocumentPath = Path.GetFullPath(path);
        BridgeWordCommandResult result = _bridge.SendWordCommandForResultAsync(new BridgeWordCommand(
                "getSections",
                SourcePath: _linkedDocumentPath))
            .GetAwaiter()
            .GetResult();

        return (result.Sections ?? [])
            .OrderBy(section => section.Index)
            .Select(section => new WordSectionInfo(section.Index, section.Name))
            .ToArray();
    }

    public void NavigateToSection(string path, int index)
    {
        _linkedDocumentPath = Path.GetFullPath(path);
        _bridge.SendWordCommandForResultAsync(new BridgeWordCommand(
                "navigateSection",
                SourcePath: _linkedDocumentPath,
                SectionIndex: index))
            .GetAwaiter()
            .GetResult();
    }

    public void NavigateToField(string path, int index)
    {
        _linkedDocumentPath = Path.GetFullPath(path);
        _bridge.SendWordCommandForResultAsync(new BridgeWordCommand(
                "navigateMergeField",
                SourcePath: _linkedDocumentPath,
                FieldIndex: index))
            .GetAwaiter()
            .GetResult();
    }

    private static bool IsWordDocument(string path)
    {
        string extension = Path.GetExtension(path);
        return extension.Equals(".doc", StringComparison.OrdinalIgnoreCase) ||
               extension.Equals(".docx", StringComparison.OrdinalIgnoreCase);
    }
}
