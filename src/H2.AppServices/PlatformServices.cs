using H2.Core;

namespace H2.AppServices;

public interface IWordIntegration
{
    string Name { get; }

    bool SupportsLiveDocumentUpdates { get; }

    DocumentUpdateResult UpdateDocument(string sourcePath, string destinationPath, FieldValueMap values);
}

public interface IWordFieldReader
{
    bool CanReadDocument(string path);

    IReadOnlyList<MergeField> ReadFields(string path);
}

public interface IWordDocumentIntegration : IWordIntegration, IWordFieldReader
{
}

public interface ILiveWordIntegration : IWordIntegration
{
    DocumentUpdateResult UpdateActiveDocument(FieldValueMap values);
}

public interface IWordDocumentLinker
{
    bool SupportsLinkedDocuments { get; }

    void OpenOrActivateDocument(string path);

    DocumentUpdateResult UpdateLinkedDocument(string path, FieldValueMap values);
}

public interface IProgressWordDocumentLinker : IWordDocumentLinker
{
    DocumentUpdateResult UpdateLinkedDocument(
        string path,
        FieldValueMap values,
        IProgress<WordUpdateProgress>? progress);
}

public sealed record WordUpdateProgress(int ProcessedFields, int TotalFields);

public interface IWordFieldInserter
{
    bool SupportsMergeFieldInsertion { get; }

    void InsertMergeField(string fieldCode, string? displayText, string? resultColorHex = null);
}

public interface IWordFieldColorizer
{
    bool SupportsFieldColoring { get; }

    void ApplyFieldColor(string path, string colorHex);
}

public interface IWordFieldMaintenance
{
    bool SupportsFieldMaintenance { get; }

    int MigrateLegacyFieldNames(string path, IReadOnlyList<FieldNameMapping> mappings);

    void ToggleFieldCodes(string path);
}

public sealed record FieldNameMapping(string OldField, string NewField);

public interface IWordFieldEditor
{
    bool SupportsFieldEditing { get; }

    IReadOnlyList<EditableWordField> ReadEditableFields(string path);

    void UpdateField(string path, int index, string name, string? format);

    WordFieldSelection? GetSelectedField(string path);
}

public interface IWordNavigation
{
    bool SupportsWordNavigation { get; }

    IReadOnlyList<WordSectionInfo> ReadSections(string path);

    void NavigateToSection(string path, int index);

    void NavigateToField(string path, int index);
}

public sealed record WordSectionInfo(int Index, string Name);

public interface IFileAssociationService
{
    bool IsSupported { get; }

    string Description { get; }
}

public interface IHotkeyService
{
    bool SupportsGlobalHotkeys { get; }

    string ShortcutHint { get; }
}

public sealed record PlatformServiceSet(
    IWordIntegration WordIntegration,
    IFileAssociationService FileAssociation,
    IHotkeyService Hotkeys,
    IAppLogger Logger)
{
    public IOfficeBridgeService? OfficeBridge { get; init; }
}
