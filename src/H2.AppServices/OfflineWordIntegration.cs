using H2.Core;
using H2.Documents;

namespace H2.AppServices;

public sealed class OfflineWordIntegration : IWordDocumentIntegration
{
    private readonly IDocxFieldReader _fieldReader;
    private readonly IDocxMergeUpdater _updater;

    public OfflineWordIntegration()
        : this(new OpenXmlDocxMergeFieldService(), new OpenXmlDocxMergeFieldService())
    {
    }

    public OfflineWordIntegration(IDocxMergeUpdater updater)
        : this(updater as IDocxFieldReader ?? new OpenXmlDocxMergeFieldService(), updater)
    {
    }

    private OfflineWordIntegration(IDocxFieldReader fieldReader, IDocxMergeUpdater updater)
    {
        _fieldReader = fieldReader;
        _updater = updater;
    }

    public string Name => "Offline OpenXML";

    public bool SupportsLiveDocumentUpdates => false;

    public bool CanReadDocument(string path)
        => Path.GetExtension(path).Equals(".docx", StringComparison.OrdinalIgnoreCase);

    public IReadOnlyList<MergeField> ReadFields(string path)
    {
        if (!CanReadDocument(path))
            throw new NotSupportedException("Offline OpenXML integration supports .docx files only.");

        return _fieldReader.ReadFields(path).Select(field => field.Field).ToArray();
    }

    public DocumentUpdateResult UpdateDocument(string sourcePath, string destinationPath, FieldValueMap values)
    {
        if (!CanReadDocument(sourcePath))
            throw new NotSupportedException("Offline OpenXML integration supports .docx files only.");

        return _updater.UpdateFields(sourcePath, destinationPath, values);
    }
}

public sealed class CompositeWordIntegration : IWordDocumentIntegration
{
    private readonly IReadOnlyList<IWordDocumentIntegration> _integrations;

    public CompositeWordIntegration(params IWordDocumentIntegration[] integrations)
    {
        _integrations = integrations.Length > 0
            ? integrations
            : throw new ArgumentException("At least one Word integration is required.", nameof(integrations));
    }

    public string Name => string.Join(" + ", _integrations.Select(integration => integration.Name));

    public bool SupportsLiveDocumentUpdates => _integrations.Any(integration => integration.SupportsLiveDocumentUpdates);

    public bool CanReadDocument(string path)
        => _integrations.Any(integration => integration.CanReadDocument(path));

    public IReadOnlyList<MergeField> ReadFields(string path)
        => Select(path).ReadFields(path);

    public DocumentUpdateResult UpdateDocument(string sourcePath, string destinationPath, FieldValueMap values)
        => Select(sourcePath).UpdateDocument(sourcePath, destinationPath, values);

    private IWordDocumentIntegration Select(string path)
        => _integrations.FirstOrDefault(integration => integration.CanReadDocument(path))
           ?? throw new NotSupportedException($"No Word integration supports '{Path.GetExtension(path)}' files.");
}

public sealed class CompositeWordFieldIntegration : IWordDocumentIntegration, IWordFieldInserter, IWordDocumentLinker, IWordFieldColorizer, IWordFieldMaintenance, IWordFieldEditor, IWordNavigation
{
    private readonly CompositeWordIntegration _documentIntegration;
    private readonly IReadOnlyList<IWordFieldInserter> _fieldInserters;
    private readonly IReadOnlyList<IWordDocumentLinker> _documentLinkers;
    private readonly IReadOnlyList<IWordFieldColorizer> _fieldColorizers;
    private readonly IReadOnlyList<IWordFieldMaintenance> _fieldMaintenance;
    private readonly IReadOnlyList<IWordFieldEditor> _fieldEditors;
    private readonly IReadOnlyList<IWordNavigation> _wordNavigation;

    public CompositeWordFieldIntegration(params IWordDocumentIntegration[] integrations)
    {
        _documentIntegration = new CompositeWordIntegration(integrations);
        _fieldInserters = integrations.OfType<IWordFieldInserter>().ToArray();
        _documentLinkers = integrations.OfType<IWordDocumentLinker>().ToArray();
        _fieldColorizers = integrations.OfType<IWordFieldColorizer>().ToArray();
        _fieldMaintenance = integrations.OfType<IWordFieldMaintenance>().ToArray();
        _fieldEditors = integrations.OfType<IWordFieldEditor>().ToArray();
        _wordNavigation = integrations.OfType<IWordNavigation>().ToArray();
    }

    public string Name => _documentIntegration.Name;

    public bool SupportsLiveDocumentUpdates => _documentIntegration.SupportsLiveDocumentUpdates;

    public bool SupportsMergeFieldInsertion
        => _fieldInserters.Any(integration => integration.SupportsMergeFieldInsertion);

    public bool SupportsLinkedDocuments
        => _documentLinkers.Any(integration => integration.SupportsLinkedDocuments);

    public bool SupportsFieldColoring
        => _fieldColorizers.Any(integration => integration.SupportsFieldColoring);

    public bool SupportsFieldMaintenance
        => _fieldMaintenance.Any(integration => integration.SupportsFieldMaintenance);

    public bool SupportsFieldEditing
        => _fieldEditors.Any(integration => integration.SupportsFieldEditing);

    public bool SupportsWordNavigation
        => _wordNavigation.Any(integration => integration.SupportsWordNavigation);

    public bool CanReadDocument(string path)
        => _documentIntegration.CanReadDocument(path);

    public IReadOnlyList<MergeField> ReadFields(string path)
        => _documentIntegration.ReadFields(path);

    public DocumentUpdateResult UpdateDocument(string sourcePath, string destinationPath, FieldValueMap values)
        => _documentIntegration.UpdateDocument(sourcePath, destinationPath, values);

    public void InsertMergeField(string fieldCode, string? displayText, string? resultColorHex = null)
    {
        IWordFieldInserter inserter = _fieldInserters.FirstOrDefault(integration => integration.SupportsMergeFieldInsertion)
            ?? throw new NotSupportedException("No Word integration supports merge field insertion.");

        inserter.InsertMergeField(fieldCode, displayText, resultColorHex);
    }

    public void OpenOrActivateDocument(string path)
    {
        IWordDocumentLinker linker = _documentLinkers.FirstOrDefault(integration => integration.SupportsLinkedDocuments)
            ?? throw new NotSupportedException("No Word integration supports linked documents.");

        linker.OpenOrActivateDocument(path);
    }

    public DocumentUpdateResult UpdateLinkedDocument(string path, FieldValueMap values)
    {
        IWordDocumentLinker linker = _documentLinkers.FirstOrDefault(integration => integration.SupportsLinkedDocuments)
            ?? throw new NotSupportedException("No Word integration supports linked documents.");

        return linker.UpdateLinkedDocument(path, values);
    }

    public void ApplyFieldColor(string path, string colorHex)
    {
        IWordFieldColorizer colorizer = _fieldColorizers.FirstOrDefault(integration => integration.SupportsFieldColoring)
            ?? throw new NotSupportedException("No Word integration supports merge field colors.");

        colorizer.ApplyFieldColor(path, colorHex);
    }

    public int MigrateLegacyFieldNames(string path, IReadOnlyList<FieldNameMapping> mappings)
    {
        IWordFieldMaintenance maintenance = _fieldMaintenance.FirstOrDefault(integration => integration.SupportsFieldMaintenance)
            ?? throw new NotSupportedException("No Word integration supports field maintenance.");
        return maintenance.MigrateLegacyFieldNames(path, mappings);
    }

    public void ToggleFieldCodes(string path)
    {
        IWordFieldMaintenance maintenance = _fieldMaintenance.FirstOrDefault(integration => integration.SupportsFieldMaintenance)
            ?? throw new NotSupportedException("No Word integration supports field maintenance.");
        maintenance.ToggleFieldCodes(path);
    }

    public IReadOnlyList<EditableWordField> ReadEditableFields(string path)
        => SelectFieldEditor().ReadEditableFields(path);

    public void UpdateField(string path, int index, string name, string? format)
        => SelectFieldEditor().UpdateField(path, index, name, format);

    public WordFieldSelection? GetSelectedField(string path)
        => SelectFieldEditor().GetSelectedField(path);

    public IReadOnlyList<WordSectionInfo> ReadSections(string path)
        => SelectWordNavigation().ReadSections(path);

    public void NavigateToSection(string path, int index)
        => SelectWordNavigation().NavigateToSection(path, index);

    public void NavigateToField(string path, int index)
        => SelectWordNavigation().NavigateToField(path, index);

    private IWordFieldEditor SelectFieldEditor()
        => _fieldEditors.FirstOrDefault(integration => integration.SupportsFieldEditing)
           ?? throw new NotSupportedException("No Word integration supports field editing.");

    private IWordNavigation SelectWordNavigation()
        => _wordNavigation.FirstOrDefault(integration => integration.SupportsWordNavigation)
           ?? throw new NotSupportedException("No Word integration supports Word navigation.");
}

public sealed class UnsupportedFileAssociationService : IFileAssociationService
{
    public bool IsSupported => false;

    public string Description => "File association is handled by OS-specific installers.";
}

public sealed class CommandOnlyHotkeyService : IHotkeyService
{
    public bool SupportsGlobalHotkeys => false;

    public string ShortcutHint => "Use in-app commands.";
}

public static class PlatformServiceFactory
{
    public static PlatformServiceSet CreateDefault()
        => new(
            new OfflineWordIntegration(),
            new UnsupportedFileAssociationService(),
            new CommandOnlyHotkeyService(),
            new TraceAppLogger());
}
