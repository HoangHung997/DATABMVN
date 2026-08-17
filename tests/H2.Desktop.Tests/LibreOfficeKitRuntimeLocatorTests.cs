using H2.Desktop.Services;
using Xunit;

namespace H2.Desktop.Tests;

public sealed class LibreOfficeKitRuntimeLocatorTests
{
    [Fact]
    public void FindInCandidate_FindsWindowsProgramLayout()
    {
        string root = CreateRuntime("program", "sofficeapp.dll");
        try
        {
            LibreOfficeKitRuntime? runtime = LibreOfficeKitRuntimeLocator.FindInCandidate(
                root,
                "sofficeapp.dll",
                "test runtime");

            Assert.NotNull(runtime);
            Assert.Equal(Path.Combine(root, "program"), runtime.ProgramDirectory);
            Assert.Equal("test runtime", runtime.Source);
        }
        finally
        {
            Directory.Delete(root, true);
        }
    }

    [Fact]
    public void FindInCandidate_FindsMacApplicationFrameworkLayout()
    {
        string root = CreateRuntime(Path.Combine("Contents", "Frameworks"), "libsofficeapp.dylib");
        try
        {
            LibreOfficeKitRuntime? runtime = LibreOfficeKitRuntimeLocator.FindInCandidate(
                root,
                "libsofficeapp.dylib");

            Assert.NotNull(runtime);
            Assert.Equal(Path.Combine(root, "Contents", "Frameworks"), runtime.ProgramDirectory);
        }
        finally
        {
            Directory.Delete(root, true);
        }
    }

    [Fact]
    public void FindInCandidate_FindsMergedLibreOfficeBuild()
    {
        string root = CreateRuntime("program", "mergedlo.dll");
        try
        {
            LibreOfficeKitRuntime? runtime = LibreOfficeKitRuntimeLocator.FindInCandidate(
                root,
                "mergedlo.dll");

            Assert.NotNull(runtime);
            Assert.EndsWith("mergedlo.dll", runtime.NativeLibraryPath, StringComparison.OrdinalIgnoreCase);
        }
        finally
        {
            Directory.Delete(root, true);
        }
    }

    [Fact]
    public void FindInCandidate_ReturnsNullForIncompleteRuntime()
    {
        string root = Path.Combine(Path.GetTempPath(), "h2-lok-tests-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        try
        {
            Assert.Null(LibreOfficeKitRuntimeLocator.FindInCandidate(root, "sofficeapp.dll"));
        }
        finally
        {
            Directory.Delete(root, true);
        }
    }

    [Fact]
    public void FindInCandidate_RejectsAffectedModernWindowsRuntime()
    {
        if (!OperatingSystem.IsWindows())
            return;

        string root = CreateRuntime("program", "mergedlo.dll");
        try
        {
            File.WriteAllText(
                Path.Combine(root, "program", "version.ini"),
                "UpdateID=LibreOffice_26.2_en-US");

            LibreOfficeKitRuntime? runtime = LibreOfficeKitRuntimeLocator.FindInCandidate(
                root,
                "mergedlo.dll");

            Assert.NotNull(runtime);
            Assert.False(runtime.IsCompatible);
            Assert.Contains("documentLoad regression", runtime.CompatibilityIssue, StringComparison.Ordinal);
        }
        finally
        {
            Directory.Delete(root, true);
        }
    }

    [Fact]
    public void FindInCandidate_RejectsAffectedLibreOffice25MinorVersion()
    {
        if (!OperatingSystem.IsWindows())
            return;

        string root = CreateRuntime("program", "mergedlo.dll");
        try
        {
            File.WriteAllText(
                Path.Combine(root, "program", "version.ini"),
                "ProductVersion=25.8.7.2\nUpdateID=LibreOffice_25_en-US");

            LibreOfficeKitRuntime? runtime = LibreOfficeKitRuntimeLocator.FindInCandidate(
                root,
                "mergedlo.dll");

            Assert.NotNull(runtime);
            Assert.Equal(new Version(25, 8, 7, 2), runtime.ProductVersion);
            Assert.False(runtime.IsCompatible);
        }
        finally
        {
            Directory.Delete(root, true);
        }
    }

    private static string CreateRuntime(string relativeProgramPath, string libraryName)
    {
        string root = Path.Combine(Path.GetTempPath(), "h2-lok-tests-" + Guid.NewGuid().ToString("N"));
        string program = Path.Combine(root, relativeProgramPath);
        Directory.CreateDirectory(program);
        File.WriteAllBytes(Path.Combine(program, libraryName), [1, 2, 3]);
        return root;
    }
}
