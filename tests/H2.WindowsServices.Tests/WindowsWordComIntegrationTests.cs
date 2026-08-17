using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using H2.AppServices;
using H2.Core;
using H2.WindowsServices;
using Xunit;

namespace H2.WindowsServices.Tests;

public sealed class WindowsWordComIntegrationTests
{
    [Fact]
    public void Metadata_ReportsLiveWindowsComIntegration()
    {
        WindowsWordComIntegration integration = new();

        Assert.Equal("Windows Word COM", integration.Name);
        Assert.True(integration.SupportsLiveDocumentUpdates);
        Assert.IsAssignableFrom<ILiveWordIntegration>(integration);
        Assert.True(integration.CanReadDocument("template.doc"));
        Assert.True(integration.CanReadDocument("template.docx"));
    }

    [Fact]
    public void UpdateDocument_RejectsMissingSourceBeforeStartingWord()
    {
        WindowsWordComIntegration integration = new();
        FieldValueMap values = new(new[]
        {
            new KeyValuePair<string, IReadOnlyList<string>>("Name", new[] { "H2" })
        });

        string missingSourcePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".docx");
        string destinationPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".docx");

        if (OperatingSystem.IsWindows())
        {
            Assert.Throws<FileNotFoundException>(() =>
                integration.UpdateDocument(missingSourcePath, destinationPath, values));
        }
        else
        {
            Assert.Throws<PlatformNotSupportedException>(() =>
                integration.UpdateDocument(missingSourcePath, destinationPath, values));
        }
    }

    [Fact]
    public void WordComSmoke_UpdatesSimpleMergeFieldWhenExplicitlyEnabled()
    {
        if (!OperatingSystem.IsWindows() ||
            !string.Equals(Environment.GetEnvironmentVariable("H2_RUN_WORD_COM_SMOKE"), "1", StringComparison.Ordinal))
        {
            return;
        }

        string root = Path.Combine(Path.GetTempPath(), "h2-word-com-smoke-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);

        try
        {
            string sourcePath = Path.Combine(root, "template.docx");
            string destinationPath = Path.Combine(root, "updated.docx");
            CreateDocxWithSimpleMergeField(sourcePath);

            FieldValueMap values = new(new[]
            {
                new KeyValuePair<string, IReadOnlyList<string>>("Name", new[] { "Word COM OK" })
            });

            DocumentUpdateResult result = new WindowsWordComIntegration()
                .UpdateDocument(sourcePath, destinationPath, values);

            Assert.Equal(1, result.UpdatedFields);
            Assert.Contains("Word COM OK", ReadAllText(destinationPath));
        }
        finally
        {
            try { Directory.Delete(root, true); } catch { }
        }
    }

    private static void CreateDocxWithSimpleMergeField(string path)
    {
        using WordprocessingDocument document = WordprocessingDocument.Create(path, DocumentFormat.OpenXml.WordprocessingDocumentType.Document);
        MainDocumentPart mainPart = document.AddMainDocumentPart();
        SimpleField field = new() { Instruction = " MERGEFIELD Name " };
        field.Append(new Run(new Text("old value")));
        mainPart.Document = new Document(new Body(new Paragraph(field)));
        mainPart.Document.Save();
    }

    private static string ReadAllText(string path)
    {
        using WordprocessingDocument document = WordprocessingDocument.Open(path, false);
        DocumentFormat.OpenXml.Wordprocessing.Document wordDocument =
            document.MainDocumentPart?.Document ?? throw new InvalidOperationException("Document body is missing.");

        return string.Join("|", wordDocument.Descendants<Text>().Select(text => text.Text));
    }

}
