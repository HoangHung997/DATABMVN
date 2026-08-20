using System.Text.Json;
using H2.AppServices;
using H2.Desktop.Services;
using Xunit;

namespace H2.Desktop.Tests;

public sealed class FieldMappingStoreTests
{
    [Fact]
    public void LoadOrCreate_PersistsAndRestoresMappings()
    {
        using var fixture = new StoreFixture();
        var store = new FieldMappingStore(fixture.ConfigurationPath);
        FieldNameMapping[] initial =
        [
            new(" TC_TenDuAn ", " TenDuAn "),
            new("GOITHAU_DIADIEM", "DIADIEM")
        ];

        IReadOnlyList<FieldNameMapping> created = store.LoadOrCreate(initial);
        IReadOnlyList<FieldNameMapping> restored = new FieldMappingStore(fixture.ConfigurationPath).Load();

        Assert.True(File.Exists(fixture.ConfigurationPath));
        Assert.Equal("TC_TenDuAn", created[0].OldField);
        Assert.Equal(created, restored);
    }

    [Fact]
    public void Save_OverwritesPreviousConfigurationIncludingEmptyList()
    {
        using var fixture = new StoreFixture();
        var store = new FieldMappingStore(fixture.ConfigurationPath);
        store.Save([new FieldNameMapping("OLD", "NEW")]);

        store.Save([]);

        Assert.Empty(store.Load());
    }

    [Fact]
    public void Import_AcceptsBareJsonArray_AndExportUsesVersionedSchema()
    {
        using var fixture = new StoreFixture();
        string importPath = Path.Combine(fixture.Root, "import.json");
        string exportPath = Path.Combine(fixture.Root, "export.json");
        File.WriteAllText(importPath, """
            [
              { "oldField": "FIELD_CU", "newField": "FIELD_MOI" }
            ]
            """);
        var store = new FieldMappingStore(fixture.ConfigurationPath);

        IReadOnlyList<FieldNameMapping> imported = store.Import(importPath);
        store.Export(exportPath, imported);

        Assert.Equal(new FieldNameMapping("FIELD_CU", "FIELD_MOI"), imported[0]);
        using JsonDocument json = JsonDocument.Parse(File.ReadAllText(exportPath));
        Assert.Equal(1, json.RootElement.GetProperty("version").GetInt32());
        Assert.Equal("FIELD_CU", json.RootElement.GetProperty("mappings")[0].GetProperty("oldField").GetString());
    }

    [Theory]
    [InlineData("", "NEW")]
    [InlineData("OLD", "")]
    public void Normalize_RejectsIncompleteRows(string oldField, string newField)
    {
        InvalidDataException error = Assert.Throws<InvalidDataException>(() =>
            FieldMappingStore.Normalize([new FieldNameMapping(oldField, newField)]));

        Assert.Contains("Field cũ", error.Message, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void Normalize_RejectsDuplicateOldFieldsIgnoringCase()
    {
        InvalidDataException error = Assert.Throws<InvalidDataException>(() =>
            FieldMappingStore.Normalize(
            [
                new FieldNameMapping("TC_TenDuAn", "TenDuAn"),
                new FieldNameMapping("tc_tenduan", "TenDuAnMoi")
            ]));

        Assert.Contains("trùng", error.Message, StringComparison.OrdinalIgnoreCase);
    }

    private sealed class StoreFixture : IDisposable
    {
        public StoreFixture()
        {
            Root = Path.Combine(Path.GetTempPath(), "h2-field-mapping-tests-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(Root);
            ConfigurationPath = Path.Combine(Root, "settings", "mappings.json");
        }

        public string Root { get; }

        public string ConfigurationPath { get; }

        public void Dispose()
        {
            try { Directory.Delete(Root, true); } catch { }
        }
    }
}
