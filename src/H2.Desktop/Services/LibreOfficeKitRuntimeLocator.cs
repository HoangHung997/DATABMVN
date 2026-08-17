using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;

namespace H2.Desktop.Services;

public sealed record LibreOfficeKitRuntime(
    string ProgramDirectory,
    string NativeLibraryPath,
    string Source,
    Version? ProductVersion,
    string? CompatibilityIssue)
{
    public bool IsCompatible => string.IsNullOrWhiteSpace(CompatibilityIssue);
}

public static class LibreOfficeKitRuntimeLocator
{
    public const string RuntimeEnvironmentVariable = "H2_LIBREOFFICE_PATH";

    public static LibreOfficeKitRuntime? TryLocate()
    {
        string[] libraryNames = OperatingSystem.IsWindows()
            ? ["sofficeapp.dll", "mergedlo.dll"]
            : ["libsofficeapp.dylib", "libmergedlo.dylib"];

        var candidates = new List<(string? Path, string Source)>
        {
            (Environment.GetEnvironmentVariable(RuntimeEnvironmentVariable), RuntimeEnvironmentVariable),
            (Path.Combine(AppContext.BaseDirectory, "LibreOffice"), "bundled runtime"),
            (Path.Combine(AppContext.BaseDirectory, "LibreOfficeKit"), "bundled runtime")
        };

        if (OperatingSystem.IsWindows())
        {
            candidates.Add((Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles),
                "LibreOffice"), "installed LibreOffice"));
            candidates.Add((Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.ProgramFilesX86),
                "LibreOffice"), "installed LibreOffice"));
        }
        else if (OperatingSystem.IsMacOS())
        {
            candidates.Add(("/Applications/LibreOffice.app", "installed LibreOffice"));
            candidates.Add((Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.UserProfile),
                "Applications/LibreOffice.app"), "installed LibreOffice"));
        }

        foreach ((string? candidate, string source) in candidates)
        {
            foreach (string libraryName in libraryNames)
            {
                LibreOfficeKitRuntime? runtime = FindInCandidate(candidate, libraryName, source);
                if (runtime != null)
                    return runtime;
            }
        }

        return null;
    }

    public static LibreOfficeKitRuntime? FindInCandidate(
        string? candidate,
        string libraryName,
        string source = "configured runtime")
    {
        if (string.IsNullOrWhiteSpace(candidate))
            return null;

        string root;
        try
        {
            root = Path.GetFullPath(candidate);
        }
        catch (Exception ex) when (ex is ArgumentException or NotSupportedException)
        {
            return null;
        }

        string[] programDirectories =
        [
            root,
            Path.Combine(root, "program"),
            Path.Combine(root, "Contents", "Frameworks"),
            Path.Combine(root, "Contents", "MacOS")
        ];

        string? programDirectory = programDirectories
            .Distinct(StringComparer.OrdinalIgnoreCase)
            .FirstOrDefault(path => File.Exists(Path.Combine(path, libraryName)));
        if (programDirectory == null)
            return null;

        string nativeLibraryPath = Path.Combine(programDirectory, libraryName);
        Version? version = ReadProductVersion(nativeLibraryPath, programDirectory);
        string? compatibilityIssue = GetCompatibilityIssue(version);
        return new LibreOfficeKitRuntime(
            programDirectory,
            nativeLibraryPath,
            source,
            version,
            compatibilityIssue);
    }

    private static Version? ReadProductVersion(string nativeLibraryPath, string programDirectory)
    {
        if (OperatingSystem.IsWindows())
        {
            try
            {
                Version? fileVersion = ParseVersion(
                    FileVersionInfo.GetVersionInfo(nativeLibraryPath).ProductVersion);
                if (fileVersion != null)
                    return fileVersion;
            }
            catch (Exception ex) when (ex is FileNotFoundException or ArgumentException)
            {
            }
        }

        string versionPath = Path.Combine(programDirectory, "version.ini");
        if (!File.Exists(versionPath))
            return null;

        foreach (string line in File.ReadLines(versionPath))
        {
            if (line.StartsWith("ProductVersion=", StringComparison.OrdinalIgnoreCase))
            {
                Version? productVersion = ParseVersion(line[(line.IndexOf('=') + 1)..]);
                if (productVersion != null)
                    return productVersion;
            }

            if (!line.StartsWith("UpdateID=LibreOffice_", StringComparison.OrdinalIgnoreCase))
                continue;

            Match match = Regex.Match(line, @"LibreOffice_(?<major>\d+)(?:\.(?<minor>\d+))?");
            if (match.Success &&
                int.TryParse(match.Groups["major"].Value, out int major))
            {
                int.TryParse(match.Groups["minor"].Value, out int minor);
                return new Version(major, minor);
            }
        }

        return null;
    }

    private static Version? ParseVersion(string? value)
    {
        Match match = Regex.Match(value ?? string.Empty, @"(?<version>\d+(?:\.\d+){1,3})");
        return match.Success && Version.TryParse(match.Groups["version"].Value, out Version? version)
            ? version
            : null;
    }

    private static string? GetCompatibilityIssue(Version? version)
    {
        if (!OperatingSystem.IsWindows() || version == null)
            return null;

        bool affected = version.Major > 25 ||
                        (version.Major == 25 && version.Minor >= 8);
        return affected
            ? $"LibreOfficeKit {version.Major}.{version.Minor} has a Windows documentLoad regression; use LibreOffice 25.2.x or the native grid."
            : null;
    }
}
