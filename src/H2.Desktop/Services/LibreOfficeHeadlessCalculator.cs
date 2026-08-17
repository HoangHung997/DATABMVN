using System;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;
using ClosedXML.Excel;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using H2.Documents;

namespace H2.Desktop.Services;

public sealed record WorkbookRecalculationResult(
    bool Success,
    bool RuntimeAvailable,
    int UpdatedFormulaCount,
    string Message);

public sealed class LibreOfficeHeadlessCalculator
{
    private static readonly TimeSpan ProcessTimeout = TimeSpan.FromMinutes(2);
    private readonly OpenXmlFormulaCacheSynchronizer _cacheSynchronizer = new();

    public async Task<WorkbookRecalculationResult> RecalculateAsync(
        string workbookPath,
        CancellationToken cancellationToken = default)
    {
        WorkbookRecalculationResult managed = await RecalculateWithClosedXmlAsync(
            workbookPath,
            cancellationToken).ConfigureAwait(false);
        if (managed.Success)
            return managed;

        string? executable = FindExecutable();
        if (executable == null)
        {
            return new WorkbookRecalculationResult(
                false,
                false,
                0,
                $"{managed.Message} LibreOffice fallback was not found; formulas will recalculate when the workbook is opened in Excel or LibreOffice.");
        }

        string workDirectory = Path.Combine(Path.GetTempPath(), $"h2-recalc-{Guid.NewGuid():N}");
        string inputDirectory = Path.Combine(workDirectory, "input");
        string outputDirectory = Path.Combine(workDirectory, "output");
        string profileDirectory = Path.Combine(workDirectory, "profile");
        string inputPath = Path.Combine(inputDirectory, "workbook.xlsx");
        string calculatedPath = Path.Combine(outputDirectory, "workbook.xlsx");
        string mergedPath = Path.Combine(
            Path.GetDirectoryName(Path.GetFullPath(workbookPath))!,
            $".{Path.GetFileName(workbookPath)}.{Guid.NewGuid():N}.tmp");

        try
        {
            Directory.CreateDirectory(inputDirectory);
            Directory.CreateDirectory(outputDirectory);
            Directory.CreateDirectory(profileDirectory);
            File.Copy(workbookPath, inputPath, true);

            var startInfo = new ProcessStartInfo(executable)
            {
                UseShellExecute = false,
                CreateNoWindow = true,
                RedirectStandardOutput = true,
                RedirectStandardError = true,
                WorkingDirectory = workDirectory
            };
            startInfo.ArgumentList.Add($"-env:UserInstallation={new Uri(profileDirectory + Path.DirectorySeparatorChar).AbsoluteUri}");
            startInfo.ArgumentList.Add("--headless");
            startInfo.ArgumentList.Add("--nologo");
            startInfo.ArgumentList.Add("--nodefault");
            startInfo.ArgumentList.Add("--nofirststartwizard");
            startInfo.ArgumentList.Add("--norestore");
            startInfo.ArgumentList.Add("--nolockcheck");
            startInfo.ArgumentList.Add("--convert-to");
            startInfo.ArgumentList.Add("xlsx");
            startInfo.ArgumentList.Add("--outdir");
            startInfo.ArgumentList.Add(outputDirectory);
            startInfo.ArgumentList.Add(inputPath);

            using Process process = Process.Start(startInfo)
                ?? throw new InvalidOperationException("Could not start LibreOffice headless.");
            Task<string> standardOutput = process.StandardOutput.ReadToEndAsync(cancellationToken);
            Task<string> standardError = process.StandardError.ReadToEndAsync(cancellationToken);
            using var timeout = CancellationTokenSource.CreateLinkedTokenSource(cancellationToken);
            timeout.CancelAfter(ProcessTimeout);
            try
            {
                await process.WaitForExitAsync(timeout.Token).ConfigureAwait(false);
            }
            catch (OperationCanceledException) when (!cancellationToken.IsCancellationRequested)
            {
                TryKill(process);
                return new WorkbookRecalculationResult(false, true, 0, "LibreOffice formula calculation timed out.");
            }

            string output = await standardOutput.ConfigureAwait(false);
            string error = await standardError.ConfigureAwait(false);
            if (process.ExitCode != 0 || !File.Exists(calculatedPath))
            {
                string detail = string.Join(" ", new[] { error, output }
                    .Where(value => !string.IsNullOrWhiteSpace(value)))
                    .Trim();
                return new WorkbookRecalculationResult(
                    false,
                    true,
                    0,
                    string.IsNullOrWhiteSpace(detail)
                        ? $"LibreOffice calculation failed with exit code {process.ExitCode}."
                        : $"LibreOffice calculation failed: {detail}");
            }

            File.Copy(workbookPath, mergedPath, true);
            int updated = _cacheSynchronizer.CopyFormulaCaches(calculatedPath, mergedPath);
            File.Move(mergedPath, workbookPath, true);
            return new WorkbookRecalculationResult(
                true,
                true,
                updated,
                $"Calculated {updated} formula cell(s) with LibreOffice headless.");
        }
        catch (OperationCanceledException)
        {
            throw;
        }
        catch (Exception ex)
        {
            return new WorkbookRecalculationResult(false, true, 0, $"Formula calculation error: {ex.Message}");
        }
        finally
        {
            TryDeleteFile(mergedPath);
            TryDeleteDirectory(workDirectory);
        }
    }

    private async Task<WorkbookRecalculationResult> RecalculateWithClosedXmlAsync(
        string workbookPath,
        CancellationToken cancellationToken)
    {
        string workDirectory = Path.Combine(Path.GetTempPath(), $"h2-managed-recalc-{Guid.NewGuid():N}");
        string inputPath = Path.Combine(workDirectory, "input.xlsx");
        string mergedPath = Path.Combine(
            Path.GetDirectoryName(Path.GetFullPath(workbookPath))!,
            $".{Path.GetFileName(workbookPath)}.{Guid.NewGuid():N}.managed.tmp");

        try
        {
            Directory.CreateDirectory(workDirectory);
            File.Copy(workbookPath, inputPath, true);
            int updated = await Task.Run(() =>
            {
                cancellationToken.ThrowIfCancellationRequested();
                using (var workbook = new XLWorkbook(inputPath))
                {
                    workbook.RecalculateAllFormulas();
                    cancellationToken.ThrowIfCancellationRequested();
                    File.Copy(workbookPath, mergedPath, true);
                    int copied = CopyClosedXmlFormulaCaches(workbook, mergedPath);
                    File.Move(mergedPath, workbookPath, true);
                    return copied;
                }
            }, cancellationToken).ConfigureAwait(false);

            return new WorkbookRecalculationResult(
                true,
                true,
                updated,
                $"Calculated {updated} formula cell(s) with the built-in engine.");
        }
        catch (OperationCanceledException)
        {
            throw;
        }
        catch (Exception ex)
        {
            return new WorkbookRecalculationResult(
                false,
                true,
                0,
                $"Built-in formula calculation could not handle this workbook: {ex.Message}");
        }
        finally
        {
            TryDeleteFile(mergedPath);
            TryDeleteDirectory(workDirectory);
        }
    }

    private static int CopyClosedXmlFormulaCaches(XLWorkbook calculated, string targetPath)
    {
        using SpreadsheetDocument target = SpreadsheetDocument.Open(targetPath, true);
        WorkbookPart workbookPart = target.WorkbookPart
            ?? throw new InvalidDataException("Target workbook part is missing.");
        Workbook workbook = workbookPart.Workbook
            ?? throw new InvalidDataException("Target workbook is missing.");
        int updated = 0;

        foreach (Sheet sheet in workbook.Sheets?.Elements<Sheet>() ?? [])
        {
            string name = sheet.Name?.Value ?? string.Empty;
            string relationshipId = sheet.Id?.Value ?? string.Empty;
            if (relationshipId.Length == 0 ||
                string.IsNullOrWhiteSpace(name) ||
                !calculated.TryGetWorksheet(name, out IXLWorksheet? calculatedSheet))
            {
                continue;
            }

            WorksheetPart worksheetPart = (WorksheetPart)workbookPart.GetPartById(relationshipId);
            Worksheet worksheet = worksheetPart.Worksheet
                ?? throw new InvalidDataException($"Target worksheet '{name}' is missing.");
            foreach (Cell cell in worksheet.Descendants<Cell>().Where(item => item.CellFormula != null))
            {
                string reference = cell.CellReference?.Value ?? string.Empty;
                if (reference.Length == 0)
                    continue;

                WriteCalculatedValue(
                    cell,
                    calculatedSheet.Cell(reference).Value,
                    cell.CellFormula?.Text ?? string.Empty);
                updated++;
            }
            worksheet.Save();
        }

        CalculationProperties calculation = workbook.CalculationProperties
            ?? workbook.AppendChild(new CalculationProperties());
        calculation.CalculationMode = CalculateModeValues.Auto;
        calculation.ForceFullCalculation = false;
        calculation.FullCalculationOnLoad = false;
        workbook.Save();
        return updated;
    }

    private static void WriteCalculatedValue(Cell cell, XLCellValue value, string formula)
    {
        cell.InlineString = null;
        bool emptyLookup = (value.IsBlank || (value.IsText && value.GetText().Length == 0)) &&
                           IsExcelZeroWhenSourceIsBlank(formula);
        if (emptyLookup)
        {
            cell.DataType = null;
            cell.CellValue = new CellValue("0");
        }
        else if (value.IsBoolean)
        {
            cell.DataType = CellValues.Boolean;
            cell.CellValue = new CellValue(value.GetBoolean() ? "1" : "0");
        }
        else if (value.IsNumber || value.IsDateTime || value.IsTimeSpan)
        {
            cell.DataType = null;
            cell.CellValue = new CellValue(value.GetUnifiedNumber().ToString("R", System.Globalization.CultureInfo.InvariantCulture));
        }
        else if (value.IsError)
        {
            cell.DataType = CellValues.Error;
            cell.CellValue = new CellValue(ToExcelError(value.GetError()));
        }
        else
        {
            cell.DataType = CellValues.String;
            cell.CellValue = new CellValue(value.IsText ? value.GetText() : string.Empty);
        }
    }

    private static bool IsExcelZeroWhenSourceIsBlank(string formula)
    {
        string normalized = formula.Trim();
        return normalized.StartsWith("VLOOKUP(", StringComparison.OrdinalIgnoreCase) ||
               Regex.IsMatch(
                   normalized,
                   @"^(?:(?:'[^']+'|[A-Za-z_][A-Za-z0-9_.]*)!)?\$?[A-Za-z]{1,3}\$?\d+$",
                   RegexOptions.CultureInvariant);
    }

    private static string ToExcelError(XLError error)
        => error switch
        {
            XLError.NullValue => "#NULL!",
            XLError.DivisionByZero => "#DIV/0!",
            XLError.IncompatibleValue => "#VALUE!",
            XLError.CellReference => "#REF!",
            XLError.NameNotRecognized => "#NAME?",
            XLError.NumberInvalid => "#NUM!",
            XLError.NoValueAvailable => "#N/A",
            _ => "#VALUE!"
        };

    public static string? FindExecutable()
    {
        LibreOfficeKitRuntime? runtime = LibreOfficeKitRuntimeLocator.TryLocate();
        string[] names = OperatingSystem.IsWindows()
            ? ["soffice.com", "soffice.exe"]
            : ["soffice"];
        string[] directories = runtime == null
            ? []
            :
            [
                runtime.ProgramDirectory,
                Path.Combine(runtime.ProgramDirectory, "program"),
                Path.GetFullPath(Path.Combine(runtime.ProgramDirectory, "..", "MacOS"))
            ];

        foreach (string directory in directories.Distinct(StringComparer.OrdinalIgnoreCase))
        {
            foreach (string name in names)
            {
                string candidate = Path.Combine(directory, name);
                if (File.Exists(candidate))
                    return candidate;
            }
        }

        string? fromPath = FindOnPath(names);
        if (fromPath != null)
            return fromPath;

        if (OperatingSystem.IsMacOS())
        {
            string systemApp = "/Applications/LibreOffice.app/Contents/MacOS/soffice";
            if (File.Exists(systemApp))
                return systemApp;
            string userApp = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.UserProfile),
                "Applications/LibreOffice.app/Contents/MacOS/soffice");
            if (File.Exists(userApp))
                return userApp;
        }

        return null;
    }

    private static string? FindOnPath(string[] names)
    {
        foreach (string directory in (Environment.GetEnvironmentVariable("PATH") ?? string.Empty)
                     .Split(Path.PathSeparator, StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries))
        {
            foreach (string name in names)
            {
                string candidate = Path.Combine(directory, name);
                if (File.Exists(candidate))
                    return candidate;
            }
        }

        return null;
    }

    private static void TryKill(Process process)
    {
        try
        {
            if (!process.HasExited)
                process.Kill(entireProcessTree: true);
        }
        catch
        {
        }
    }

    private static void TryDeleteFile(string path)
    {
        try
        {
            if (File.Exists(path))
                File.Delete(path);
        }
        catch
        {
        }
    }

    private static void TryDeleteDirectory(string path)
    {
        try
        {
            if (Directory.Exists(path))
                Directory.Delete(path, true);
        }
        catch
        {
        }
    }
}
