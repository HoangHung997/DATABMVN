using H2.AppServices;
using H2.Core;
using H2.Desktop.ViewModels;
using Xunit;

namespace H2.Desktop.Tests;

public sealed class UpdateVerNewViewModelTests
{
    [Fact]
    public void BuildInitialFieldMappings_SeedsOldRulesAndConcreteTcFields()
    {
        using var fixture = new WordFixture();
        var integration = new FakeMaintenanceIntegration();
        var viewModel = CreateViewModel(integration);
        viewModel.WordPath = fixture.WordPath;

        IReadOnlyList<FieldNameMapping> mappings = viewModel.BuildInitialFieldMappings();

        Assert.Contains(new FieldNameMapping("GOITHAU_TENDUAN", "TENDUAN"), mappings);
        Assert.Contains(new FieldNameMapping("GOITHAU_DIADIEM", "DIADIEM"), mappings);
        Assert.Contains(new FieldNameMapping("TC_TenDuAn", "TenDuAn"), mappings);
        Assert.Single(mappings, mapping =>
            mapping.OldField.Equals("TC_TenDuAn", StringComparison.OrdinalIgnoreCase));
        Assert.DoesNotContain(mappings, mapping => mapping.OldField == "TenDuAn");
    }

    [Fact]
    public void UpdateVerNew_UsesOnlyMappingsProvidedByUser()
    {
        using var fixture = new WordFixture();
        var integration = new FakeMaintenanceIntegration();
        var viewModel = CreateViewModel(integration);
        viewModel.WordPath = fixture.WordPath;
        FieldNameMapping[] mappings = [new("OLD", "NEW")];

        viewModel.UpdateVerNew(mappings);

        Assert.Equal(mappings, integration.ReceivedMappings);
        Assert.Contains("1 legacy field", viewModel.StatusMessage, StringComparison.OrdinalIgnoreCase);
    }

    private static MainViewModel CreateViewModel(FakeMaintenanceIntegration integration)
        => new(new PlatformServiceSet(
            integration,
            new UnsupportedFileAssociationService(),
            new CommandOnlyHotkeyService(),
            new TraceAppLogger()));

    private sealed class FakeMaintenanceIntegration : IWordIntegration, IWordFieldReader, IWordFieldMaintenance
    {
        public string Name => "Fake maintenance";

        public bool SupportsLiveDocumentUpdates => true;

        public bool SupportsFieldMaintenance => true;

        public IReadOnlyList<FieldNameMapping>? ReceivedMappings { get; private set; }

        public bool CanReadDocument(string path) => true;

        public IReadOnlyList<MergeField> ReadFields(string path)
            =>
            [
                new MergeField("TC_TenDuAn", null, " MERGEFIELD TC_TenDuAn "),
                new MergeField("tc_tenduan", null, " MERGEFIELD tc_tenduan "),
                new MergeField("TenDuAn", null, " MERGEFIELD TenDuAn ")
            ];

        public DocumentUpdateResult UpdateDocument(string sourcePath, string destinationPath, FieldValueMap values)
            => new(0, 0, []);

        public int MigrateLegacyFieldNames(string path, IReadOnlyList<FieldNameMapping> mappings)
        {
            ReceivedMappings = mappings;
            return mappings.Count;
        }

        public void ToggleFieldCodes(string path)
        {
        }
    }

    private sealed class WordFixture : IDisposable
    {
        private readonly string _root;

        public WordFixture()
        {
            _root = Path.Combine(Path.GetTempPath(), "h2-update-ver-new-tests-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(_root);
            WordPath = Path.Combine(_root, "template.docx");
            File.WriteAllBytes(WordPath, []);
        }

        public string WordPath { get; }

        public void Dispose()
        {
            try { Directory.Delete(_root, true); } catch { }
        }
    }
}
