using H2.Core;
using Xunit;

namespace H2.AppServices.Tests;

public sealed class OfficeJsWordBridgeIntegrationTests
{
    [Fact]
    public void InsertMergeField_SendsOfficeJsBridgeCommand()
    {
        var bridge = new FakeOfficeBridge();
        var integration = new OfficeJsWordBridgeIntegration(new FakeWordIntegration(), bridge);

        integration.InsertMergeField("TenDuAn \\@ \"Rutgon0\"", "H2");

        Assert.NotNull(bridge.LastCommand);
        Assert.Equal("insertMergeField", bridge.LastCommand!.Type);
        Assert.Equal("TenDuAn \\@ \"Rutgon0\"", bridge.LastCommand.FieldCode);
        Assert.Equal("H2", bridge.LastCommand.DisplayText);
    }

    [Fact]
    public void OpenOrActivateDocument_UsesOfficeBridge()
    {
        var bridge = new FakeOfficeBridge();
        var integration = new OfficeJsWordBridgeIntegration(new FakeWordIntegration(), bridge);

        integration.OpenOrActivateDocument(@"C:\Data\template.docx");

        Assert.Equal(@"C:\Data\template.docx", bridge.OpenedPath);
    }

    [Fact]
    public void UpdateLinkedDocument_SendsOfficeJsUpdateCommandWithValues()
    {
        var bridge = new FakeOfficeBridge
        {
            NextResult = new BridgeWordCommandResult(
                1,
                1,
                [new BridgeWordFieldResult("NhaThau_Ten", true, "Contractor Name", null)])
        };
        var integration = new OfficeJsWordBridgeIntegration(new FakeWordIntegration(), bridge);
        var values = new FieldValueMap(new[]
        {
            new KeyValuePair<string, IReadOnlyList<string>>("DVTC_Ten", new[] { "Contractor Name" })
        });
        var progressValues = new List<WordUpdateProgress>();

        DocumentUpdateResult result = integration.UpdateLinkedDocument(
            @"C:\Data\template.docx",
            values,
            new InlineProgress<WordUpdateProgress>(progressValues.Add));

        Assert.NotNull(bridge.LastCommand);
        Assert.Equal("updateMergeFields", bridge.LastCommand!.Type);
        Assert.Equal(@"C:\Data\template.docx", bridge.LastCommand.SourcePath);
        Assert.NotNull(bridge.LastCommand.FieldValues);
        Assert.Equal("Contractor Name", bridge.LastCommand.FieldValues!["NhaThau_Ten"][0]);
        Assert.Equal(1, result.TotalFields);
        Assert.Equal(1, result.UpdatedFields);
        Assert.Equal(new WordUpdateProgress(0, 0), progressValues[0]);
        Assert.Equal(new WordUpdateProgress(1, 1), progressValues[^1]);
    }

    [Fact]
    public void CanReadDocument_AllowsLegacyDocForLiveMacBridge()
    {
        var integration = new OfficeJsWordBridgeIntegration(new FakeWordIntegration(), new FakeOfficeBridge());

        Assert.True(integration.CanReadDocument("template.doc"));
        Assert.Empty(integration.ReadFields("template.doc"));
    }

    [Fact]
    public void MigrateLegacyFieldNames_SendsUserMappingsToOfficeJs()
    {
        var bridge = new FakeOfficeBridge
        {
            NextResult = new BridgeWordCommandResult(2, 2, [])
        };
        var integration = new OfficeJsWordBridgeIntegration(new FakeWordIntegration(), bridge);
        FieldNameMapping[] mappings =
        [
            new("TC_TenDuAn", "TenDuAn"),
            new("Field Cu", "Field Moi")
        ];

        int changed = integration.MigrateLegacyFieldNames(@"C:\Data\template.docx", mappings);

        Assert.Equal(2, changed);
        Assert.Equal("migrateLegacyFields", bridge.LastCommand!.Type);
        Assert.Equal(mappings, bridge.LastCommand.FieldNameMappings);
    }

    [Fact]
    public void ReadEditableFields_MapsEveryBridgeFieldOccurrence()
    {
        var bridge = new FakeOfficeBridge
        {
            NextResult = new BridgeWordCommandResult(
                2,
                0,
                [
                    new BridgeWordFieldResult("TenDuAn", false, null, null, 0, "Rutgon0", "body", RawCode: " MERGEFIELD TenDuAn ", ResultText: "H2"),
                    new BridgeWordFieldResult("TenDuAn", false, null, null, 1, "Upper", "header", RawCode: " MERGEFIELD TenDuAn ", ResultText: "H2")
                ])
        };
        var integration = new OfficeJsWordBridgeIntegration(new FakeWordIntegration(), bridge);

        IReadOnlyList<EditableWordField> fields = integration.ReadEditableFields(@"C:\Data\template.docx");

        Assert.Equal("getMergeFields", bridge.LastCommand!.Type);
        Assert.Equal(2, fields.Count);
        Assert.Equal(1, fields[1].Index);
        Assert.Equal("UPPER", fields[1].Format);
    }

    [Fact]
    public void UpdateField_SendsIndexNameAndFormatToOfficeJs()
    {
        var bridge = new FakeOfficeBridge();
        var integration = new OfficeJsWordBridgeIntegration(new FakeWordIntegration(), bridge);

        integration.UpdateField(@"C:\Data\template.docx", 4, "DiaDiemMoi", "Upper");

        Assert.Equal("updateMergeField", bridge.LastCommand!.Type);
        Assert.Equal(4, bridge.LastCommand.FieldIndex);
        Assert.Equal("DiaDiemMoi", bridge.LastCommand.FieldName);
        Assert.Equal("UPPER", bridge.LastCommand.FieldFormat);
    }

    [Fact]
    public void ReadSections_MapsOfficeJsSections()
    {
        var bridge = new FakeOfficeBridge
        {
            NextResult = new BridgeWordCommandResult(
                0,
                0,
                [],
                Sections:
                [
                    new BridgeWordSectionResult(0, "Section 1"),
                    new BridgeWordSectionResult(1, "Section 2")
                ])
        };
        var integration = new OfficeJsWordBridgeIntegration(new FakeWordIntegration(), bridge);

        IReadOnlyList<WordSectionInfo> sections = integration.ReadSections(@"C:\Data\template.docx");

        Assert.Equal("getSections", bridge.LastCommand!.Type);
        Assert.Equal(["Section 1", "Section 2"], sections.Select(section => section.Name));
    }

    [Fact]
    public void NavigateToSectionAndField_SendOfficeJsNavigationCommands()
    {
        var bridge = new FakeOfficeBridge();
        var integration = new OfficeJsWordBridgeIntegration(new FakeWordIntegration(), bridge);

        integration.NavigateToSection(@"C:\Data\template.docx", 2);
        Assert.Equal("navigateSection", bridge.LastCommand!.Type);
        Assert.Equal(2, bridge.LastCommand.SectionIndex);

        integration.NavigateToField(@"C:\Data\template.docx", 7);
        Assert.Equal("navigateMergeField", bridge.LastCommand!.Type);
        Assert.Equal(7, bridge.LastCommand.FieldIndex);
    }

    private sealed class FakeWordIntegration : IWordDocumentIntegration
    {
        public string Name => "Fake";

        public bool SupportsLiveDocumentUpdates => false;

        public bool CanReadDocument(string path)
            => Path.GetExtension(path).Equals(".docx", StringComparison.OrdinalIgnoreCase);

        public IReadOnlyList<MergeField> ReadFields(string path)
            => [];

        public DocumentUpdateResult UpdateDocument(string sourcePath, string destinationPath, FieldValueMap values)
            => new(0, 0, []);
    }

    private sealed class FakeOfficeBridge : IOfficeBridgeService
    {
        public string Name => "Fake bridge";

        public bool IsRunning => true;

        public Uri? BaseUri => new("http://127.0.0.1:19000/");

        public Uri? SpreadsheetUri => new("http://127.0.0.1:19000/spreadsheet/index.html");

        public Uri? WordTaskPaneUri => new("http://127.0.0.1:19000/word/taskpane.html");

        public int ConnectedWordClients => 1;

        public string StatusDescription => "Fake bridge running.";

        public event EventHandler<BridgeWorkbookSaveRequestedEventArgs>? WorkbookSaveRequested
        {
            add { }
            remove { }
        }

        public BridgeWordCommand? LastCommand { get; private set; }

        public string? OpenedPath { get; private set; }

        public BridgeWordCommandResult NextResult { get; set; } = new(0, 0, []);

        public void Start()
        {
        }

        public void PublishWorkbook(BridgeWorkbookSnapshot workbook)
        {
        }

        public void PublishContext(BridgeAppContext context)
        {
        }

        public void OpenWordDocument(string path)
        {
            OpenedPath = path;
        }

        public Task SendWordCommandAsync(BridgeWordCommand command, CancellationToken cancellationToken = default)
        {
            LastCommand = command;
            return Task.CompletedTask;
        }

        public Task<BridgeWordCommandResult> SendWordCommandForResultAsync(
            BridgeWordCommand command,
            CancellationToken cancellationToken = default)
        {
            LastCommand = command;
            return Task.FromResult(NextResult);
        }

        public void Dispose()
        {
        }
    }
}

internal sealed class InlineProgress<T>(Action<T> report) : IProgress<T>
{
    public void Report(T value)
        => report(value);
}
