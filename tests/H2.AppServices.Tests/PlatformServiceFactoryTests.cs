using H2.AppServices;
using Xunit;

namespace H2.AppServices.Tests;

public sealed class PlatformServiceFactoryTests
{
    [Fact]
    public void CreateDefault_UsesOfflineWordIntegration()
    {
        PlatformServiceSet services = PlatformServiceFactory.CreateDefault();

        Assert.Equal("Offline OpenXML", services.WordIntegration.Name);
        Assert.False(services.WordIntegration.SupportsLiveDocumentUpdates);
    }

    [Fact]
    public void CreateDefault_UsesInstallerOwnedFileAssociation()
    {
        PlatformServiceSet services = PlatformServiceFactory.CreateDefault();

        Assert.False(services.FileAssociation.IsSupported);
    }

    [Fact]
    public void CreateDefault_UsesCommandOnlyHotkeys()
    {
        PlatformServiceSet services = PlatformServiceFactory.CreateDefault();

        Assert.False(services.Hotkeys.SupportsGlobalHotkeys);
    }

    [Fact]
    public void CreateDefault_UsesTraceLogger()
    {
        PlatformServiceSet services = PlatformServiceFactory.CreateDefault();

        Assert.IsType<TraceAppLogger>(services.Logger);
    }
}

public sealed class LaunchFileClassifierTests
{
    [Theory]
    [InlineData(@"C:\Data\input.dlda")]
    [InlineData(@"C:\Data\input.xlsx")]
    [InlineData("/Users/h2/input.DLDA")]
    public void Classify_DetectsWorkbookFiles(string path)
    {
        Assert.Equal(LaunchFileKind.Workbook, LaunchFileClassifier.Classify(path));
    }

    [Theory]
    [InlineData(@"C:\Data\template.docx")]
    [InlineData(@"C:\Data\template.doc")]
    [InlineData("/Users/h2/template.DOCX")]
    public void Classify_DetectsWordDocuments(string path)
    {
        Assert.Equal(LaunchFileKind.WordDocument, LaunchFileClassifier.Classify(path));
    }

    [Theory]
    [InlineData("")]
    [InlineData("notes.txt")]
    [InlineData("--verbose")]
    public void Classify_RejectsUnsupportedInputs(string path)
    {
        Assert.Equal(LaunchFileKind.Unknown, LaunchFileClassifier.Classify(path));
    }
}
