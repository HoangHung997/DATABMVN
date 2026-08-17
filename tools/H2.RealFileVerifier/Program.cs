using System.Runtime.InteropServices;
using System.Diagnostics;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using H2.AppServices;
using H2.Core;
using H2.Documents;
using H2.WindowsServices;
using Microsoft.CSharp.RuntimeBinder;

namespace H2.RealFileVerifier;

internal static class Program
{
    private static readonly OpenXmlWorkbookReader WorkbookReader = new();
    private static readonly OpenXmlDocxMergeFieldService DocxService = new();

    public static int Main(string[] args)
    {
        VerifierOptions options = VerifierOptions.Parse(args);
        Directory.CreateDirectory(options.OutputDirectory);

        var report = new MarkdownReport();
        report.AddTitle("H2 Ver2 Real File Verification");
        report.AddLine($"Test dir: `{options.TestDirectory}`");
        report.AddLine($"Output dir: `{options.OutputDirectory}`");
        report.AddLine(string.Empty);

        try
        {
            VerificationSummary summary = Verify(options, report);
            string reportPath = Path.Combine(options.OutputDirectory, "real-file-report.md");
            File.WriteAllText(reportPath, report.ToString());
            Console.WriteLine($"Report: {reportPath}");

            if (summary.Errors.Count > 0)
            {
                foreach (string error in summary.Errors)
                    Console.Error.WriteLine(error);

                return 1;
            }

            Console.WriteLine("Real file verification completed.");
            return 0;
        }
        catch (Exception ex)
        {
            report.AddSection("Fatal Error");
            report.AddLine($"{ex.GetType().Name}: {ex.Message}");
            string reportPath = Path.Combine(options.OutputDirectory, "real-file-report.md");
            File.WriteAllText(reportPath, report.ToString());
            Console.Error.WriteLine(ex);
            Console.Error.WriteLine($"Report: {reportPath}");
            return 1;
        }
    }

    private static VerificationSummary Verify(VerifierOptions options, MarkdownReport report)
    {
        var summary = new VerificationSummary();

        FileInfo[] workbookFiles = Directory.GetFiles(options.TestDirectory)
            .Where(path => !IsOfficeTempFile(path))
            .Where(path => LaunchFileClassifier.Classify(path) == LaunchFileKind.Workbook)
            .Select(path => new FileInfo(path))
            .OrderBy(file => file.Name)
            .ToArray();

        FileInfo[] wordFiles = Directory.GetFiles(options.TestDirectory)
            .Where(path => !IsOfficeTempFile(path))
            .Where(IsSupportedWordFile)
            .Select(path => new FileInfo(path))
            .OrderBy(file => file.Name)
            .ToArray();

        report.AddSection("Input Files");
        report.AddLine($"- Workbooks: {workbookFiles.Length}");
        foreach (FileInfo file in workbookFiles)
            report.AddLine($"  - `{file.Name}` ({file.Length:N0} bytes)");
        report.AddLine($"- Word documents: {wordFiles.Length}");
        foreach (FileInfo file in wordFiles)
            report.AddLine($"  - `{file.Name}` ({file.Length:N0} bytes)");

        if (workbookFiles.Length == 0)
            summary.Errors.Add("No .dlda/.xlsx workbook was found.");

        if (wordFiles.Length == 0)
            summary.Errors.Add("No .doc/.docx Word file was found.");

        List<WorkbookCandidate> sheets = ReadWorkbookCandidates(workbookFiles, report, summary);
        VerifyWorkbookEditRoundTrip(workbookFiles, options.OutputDirectory, report, summary);
        foreach (FileInfo wordFile in wordFiles)
            VerifyWordFile(wordFile, sheets, options.OutputDirectory, report, summary);
        VerifyFormatMatrix(wordFiles, options.OutputDirectory, report, summary);

        report.AddSection("Summary");
        report.AddLine($"- Errors: {summary.Errors.Count}");
        foreach (string error in summary.Errors)
            report.AddLine($"  - {error}");
        report.AddLine($"- Warnings: {summary.Warnings.Count}");
        foreach (string warning in summary.Warnings)
            report.AddLine($"  - {warning}");

        return summary;
    }

    private static List<WorkbookCandidate> ReadWorkbookCandidates(
        IReadOnlyList<FileInfo> workbookFiles,
        MarkdownReport report,
        VerificationSummary summary)
    {
        var candidates = new List<WorkbookCandidate>();
        report.AddSection("Workbook Read");

        foreach (FileInfo file in workbookFiles)
        {
            try
            {
                Stopwatch readWatch = Stopwatch.StartNew();
                IReadOnlyList<WorkbookTableData> tables = WorkbookReader.ReadTables(file.FullName);
                readWatch.Stop();
                IReadOnlyList<string> sheetNames = tables.Select(table => table.Name).ToList();
                report.AddLine($"- `{file.Name}` sheets: {string.Join(", ", sheetNames.Select(x => $"`{x}`"))}");
                report.AddLine($"  - initial batch read: {readWatch.Elapsed.TotalMilliseconds:N1} ms");

                const int benchmarkIterations = 3;
                Stopwatch batchReadWatch = Stopwatch.StartNew();
                int batchReadRows = 0;
                for (int iteration = 0; iteration < benchmarkIterations; iteration++)
                    batchReadRows += WorkbookReader.ReadTables(file.FullName).Sum(table => table.Rows.Count);
                batchReadWatch.Stop();
                Stopwatch repeatedReadWatch = Stopwatch.StartNew();
                int repeatedReadRows = 0;
                for (int iteration = 0; iteration < benchmarkIterations; iteration++)
                {
                    repeatedReadRows += sheetNames.Sum(sheetName =>
                        WorkbookReader.ReadTable(file.FullName, sheetName).Rows.Count);
                }
                repeatedReadWatch.Stop();
                report.AddLine(
                    $"  - warm batch read average: {batchReadWatch.Elapsed.TotalMilliseconds / benchmarkIterations:N1} ms " +
                    $"({batchReadRows / benchmarkIterations:N0} rows)");
                report.AddLine(
                    $"  - warm repeated per-sheet average: {repeatedReadWatch.Elapsed.TotalMilliseconds / benchmarkIterations:N1} ms " +
                    $"({repeatedReadRows / benchmarkIterations:N0} rows)");

                foreach (WorkbookTableData table in tables)
                {
                    WorkbookSheetData sheet = BuildSheetData(table);
                    List<string> cellValues = sheet.Headers
                        .Concat(sheet.Rows.SelectMany(row => row))
                        .ToList();
                    int unresolvedLineBreaks = cellValues.Count(ContainsOpenXmlLineBreakEscape);
                    int multilineCells = cellValues.Count(value => value.Contains('\r') || value.Contains('\n'));
                    int formattedCells = table.CellFormats?.Sum(row => row.Count(format => format?.StyleIndex > 0)) ?? 0;
                    int customColumnWidths = table.ColumnWidths?.Count(width => width is > 0) ?? 0;
                    int customRowHeights = table.RowHeights?.Count(height => height is > 0) ?? 0;
                    string freezePane = table.FreezePane is { IsFrozen: true } freeze
                        ? $"{freeze.FrozenRows} row(s)/{freeze.FrozenColumns} column(s)"
                        : "none";
                    if (unresolvedLineBreaks > 0)
                    {
                        summary.Errors.Add(
                            $"Workbook read left {unresolvedLineBreaks} OpenXML line-break escape(s) in {file.Name}/{sheet.Name}.");
                    }

                    candidates.Add(new WorkbookCandidate(file, sheet));
                    report.AddLine(
                        $"  - `{sheet.Name}` rows: {sheet.Rows.Count:N0}, headers: {sheet.Headers.Count:N0}, " +
                        $"multiline cells: {multilineCells:N0}, unresolved line-break escapes: {unresolvedLineBreaks:N0}, " +
                        $"formatted cells: {formattedCells:N0}, sized columns/rows: {customColumnWidths:N0}/{customRowHeights:N0}, " +
                        $"freeze pane: {freezePane}");
                }
            }
            catch (Exception ex)
            {
                summary.Errors.Add($"Workbook read failed for {file.Name}: {ex.Message}");
                report.AddLine($"- `{file.Name}` failed: {ex.GetType().Name}: {ex.Message}");
            }
        }

        return candidates;
    }

    private static bool ContainsOpenXmlLineBreakEscape(string value)
        => value.Contains("_x000D_", StringComparison.OrdinalIgnoreCase) ||
           value.Contains("_x000A_", StringComparison.OrdinalIgnoreCase);

    private static WorkbookSheetData BuildSheetData(WorkbookTableData table)
    {
        IEnumerable<KeyValuePair<string, IReadOnlyList<string>>> values = table.Rows
            .Where(row => row.Count > 0 && !string.IsNullOrWhiteSpace(row[0]))
            .Select(row => new KeyValuePair<string, IReadOnlyList<string>>(row[0], row.Skip(1).ToList()));
        return new WorkbookSheetData(table.Name, table.Headers, table.Rows, new FieldValueMap(values));
    }

    private static void VerifyWorkbookEditRoundTrip(
        IReadOnlyList<FileInfo> workbookFiles,
        string outputDirectory,
        MarkdownReport report,
        VerificationSummary summary)
    {
        report.AddSection("Workbook Edit Save");

        foreach (FileInfo file in workbookFiles)
        {
            try
            {
                string copyPath = Path.Combine(
                    outputDirectory,
                    $"{Path.GetFileNameWithoutExtension(file.Name)}_editcheck{file.Extension}");
                File.Copy(file.FullName, copyPath, true);

                IReadOnlyList<string> sheetNames = WorkbookReader.GetSheetNames(copyPath);
                if (sheetNames.Count == 0)
                {
                    summary.Errors.Add($"Workbook edit failed for {file.Name}: no sheets found.");
                    report.AddLine($"- `{file.Name}` failed: no sheets found.");
                    continue;
                }

                (string sheetName, WorkbookTableData table) = sheetNames
                    .Select(name => (Name: name, Table: WorkbookReader.ReadTable(copyPath, name)))
                    .OrderByDescending(candidate => FormulaCount(candidate.Table))
                    .Select(candidate => (candidate.Name, candidate.Table))
                    .First();
                string originalFormulaSignature = FormulaSignature(table);
                int originalFormulaCount = FormulaCount(table);
                string originalFormatSignature = FormatSignature(table);
                string originalColumnWidthSignature = DimensionSignature(table.ColumnWidths);
                string originalRowHeightSignature = DimensionSignature(table.RowHeights);
                WorkbookFreezePane? originalFreezePane = table.FreezePane;
                if (!TryFindEditableCell(table, out int rowIndex, out int columnIndex))
                {
                    summary.Warnings.Add($"Workbook edit skipped for {file.Name}: no editable cells found.");
                    report.AddLine($"- `{file.Name}` skipped: no editable cells found.");
                    continue;
                }

                string originalValue = GetCellValue(table, rowIndex, columnIndex);
                string marker = $"H2_EDIT_CHECK_{Guid.NewGuid():N}";

                WorkbookReader.SaveTable(copyPath, sheetName, table with
                {
                    Rows = BuildEditedRows(table, rowIndex, columnIndex, marker)
                });

                WorkbookTableData edited = WorkbookReader.ReadTable(copyPath, sheetName);
                string editedValue = GetCellValue(edited, rowIndex, columnIndex);
                if (!string.Equals(editedValue, marker, StringComparison.Ordinal))
                    throw new InvalidDataException($"Edited cell was not saved. Expected '{marker}', read '{editedValue}'.");

                WorkbookReader.SaveTable(copyPath, sheetName, edited with
                {
                    Rows = BuildEditedRows(edited, rowIndex, columnIndex, originalValue)
                });

                WorkbookTableData restored = WorkbookReader.ReadTable(copyPath, sheetName);
                string restoredValue = GetCellValue(restored, rowIndex, columnIndex);
                if (!string.Equals(restoredValue, originalValue, StringComparison.Ordinal))
                    throw new InvalidDataException($"Edited cell was not restored. Expected '{originalValue}', read '{restoredValue}'.");
                if (!string.Equals(FormulaSignature(restored), originalFormulaSignature, StringComparison.Ordinal))
                    throw new InvalidDataException("Workbook formulas changed during edit/save round trip.");
                if (!string.Equals(FormatSignature(restored), originalFormatSignature, StringComparison.Ordinal))
                    throw new InvalidDataException("Workbook cell formats changed during edit/save round trip.");
                if (!string.Equals(DimensionSignature(restored.ColumnWidths), originalColumnWidthSignature, StringComparison.Ordinal))
                    throw new InvalidDataException("Workbook column widths changed during edit/save round trip.");
                if (!string.Equals(DimensionSignature(restored.RowHeights), originalRowHeightSignature, StringComparison.Ordinal))
                    throw new InvalidDataException("Workbook row heights changed during edit/save round trip.");
                if (restored.FreezePane != originalFreezePane)
                    throw new InvalidDataException("Workbook freeze pane changed during edit/save round trip.");

                int formattedCells = restored.CellFormats?.Sum(row => row.Count(format => format?.StyleIndex > 0)) ?? 0;
                report.AddLine(
                    $"- `{file.Name}` edit/save ok: `{sheetName}` R{rowIndex + 2}:C{columnIndex + 1}; " +
                    $"formulas preserved: {originalFormulaCount}; formatted cells preserved: {formattedCells}; " +
                    $"freeze pane preserved: {originalFreezePane?.IsFrozen == true}");
            }
            catch (Exception ex)
            {
                summary.Errors.Add($"Workbook edit failed for {file.Name}: {ex.Message}");
                report.AddLine($"- `{file.Name}` failed: {ex.GetType().Name}: {ex.Message}");
            }
        }
    }

    private static int FormulaCount(WorkbookTableData table)
        => table.Formulas?.Sum(row => row.Count(formula => !string.IsNullOrWhiteSpace(formula))) ?? 0;

    private static string FormulaSignature(WorkbookTableData table)
        => string.Join(
            "|",
            table.Formulas?.SelectMany((row, rowIndex) => row.Select((formula, columnIndex) =>
                    string.IsNullOrWhiteSpace(formula) ? null : $"{rowIndex}:{columnIndex}:{formula}"))
                .Where(item => item != null)
            ?? []);

    private static string FormatSignature(WorkbookTableData table)
        => string.Join(
            "|",
            table.CellFormats?.SelectMany((row, rowIndex) => row.Select((format, columnIndex) =>
                    format == null
                        ? null
                        : $"{rowIndex}:{columnIndex}:{format.StyleIndex}:{format.FontName}:{format.FontSize}:" +
                          $"{format.FontColor}:{format.Bold}:{format.Italic}:{format.Underline}:{format.Strike}:" +
                          $"{format.FillColor}:{format.NumberFormat}:{format.HorizontalAlignment}:" +
                          $"{format.VerticalAlignment}:{format.WrapText}"))
                .Where(item => item != null)
            ?? []);

    private static string DimensionSignature(IReadOnlyList<double?>? dimensions)
        => string.Join(
            "|",
            dimensions?.Select((value, index) => value is > 0 ? $"{index}:{Math.Round(value.Value, 2)}" : null)
                .Where(item => item != null)
            ?? []);

    private static bool TryFindEditableCell(WorkbookTableData table, out int rowIndex, out int columnIndex)
    {
        for (int i = 0; i < table.Rows.Count; i++)
        {
            if (table.Rows[i].Count > 1)
            {
                rowIndex = i;
                columnIndex = 1;
                return true;
            }
        }

        for (int i = 0; i < table.Rows.Count; i++)
        {
            if (table.Rows[i].Count > 0)
            {
                rowIndex = i;
                columnIndex = 0;
                return true;
            }
        }

        rowIndex = -1;
        columnIndex = -1;
        return false;
    }

    private static IReadOnlyList<IReadOnlyList<string>> BuildEditedRows(
        WorkbookTableData table,
        int rowIndex,
        int columnIndex,
        string value)
    {
        List<List<string>> rows = table.Rows.Select(row => row.ToList()).ToList();
        while (rows[rowIndex].Count <= columnIndex)
            rows[rowIndex].Add(string.Empty);

        rows[rowIndex][columnIndex] = value;
        return rows.Select(row => (IReadOnlyList<string>)row).ToList();
    }

    private static string GetCellValue(WorkbookTableData table, int rowIndex, int columnIndex)
    {
        if (rowIndex < 0 || rowIndex >= table.Rows.Count)
            return string.Empty;

        IReadOnlyList<string> row = table.Rows[rowIndex];
        return columnIndex >= 0 && columnIndex < row.Count ? row[columnIndex] : string.Empty;
    }

    private static void VerifyWordFile(
        FileInfo wordFile,
        IReadOnlyList<WorkbookCandidate> sheets,
        string outputDirectory,
        MarkdownReport report,
        VerificationSummary summary)
    {
        report.AddSection($"Word: {wordFile.Name}");

        try
        {
            string verificationSourcePath = CopyWordFileForVerification(wordFile, outputDirectory);
            IReadOnlyList<MergeField> fields = ReadWordFields(verificationSourcePath);
            IReadOnlyList<MergeField> mergeFields = fields
                .Where(field => !string.IsNullOrWhiteSpace(field.Name))
                .ToArray();

            report.AddLine($"- Merge fields: {mergeFields.Count:N0}");
            foreach (var group in mergeFields.GroupBy(field => field.Name, StringComparer.OrdinalIgnoreCase).OrderBy(group => group.Key))
                report.AddLine($"  - `{group.Key}` x {group.Count():N0}");

            if (mergeFields.Count == 0)
            {
                summary.Errors.Add($"No MERGEFIELD fields found in {wordFile.Name}.");
                return;
            }

            WorkbookCandidate candidate = SelectBestSheet(sheets, mergeFields);
            int matchCount = CountMatches(candidate.Sheet.FieldValues, mergeFields);
            report.AddLine($"- Selected sheet: `{candidate.Workbook.Name}` / `{candidate.Sheet.Name}` ({matchCount:N0}/{mergeFields.Count:N0} matched field instances)");

            if (matchCount == 0)
            {
                summary.Errors.Add($"No workbook values matched merge fields in {wordFile.Name}.");
                return;
            }

            string destinationPath = Path.Combine(
                outputDirectory,
                $"{Path.GetFileNameWithoutExtension(wordFile.Name)}_updated.docx");

            DocumentUpdateResult result = UpdateWordFile(verificationSourcePath, destinationPath, candidate.Sheet.FieldValues);
            ValidateDocx(destinationPath);

            report.AddLine($"- Source copy: `{verificationSourcePath}`");
            report.AddLine($"- Output: `{destinationPath}`");
            report.AddLine($"- Updated fields: {result.UpdatedFields:N0}/{result.TotalFields:N0}");
            report.AddLine($"- Failed fields: {result.FailedFields:N0}");

            IReadOnlyList<string> missingFieldNames = result.Results
                .Where(item => !item.Updated)
                .Select(item => item.Field.Name)
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .Order(StringComparer.OrdinalIgnoreCase)
                .ToArray();

            if (missingFieldNames.Count > 0)
            {
                string missing = string.Join(", ", missingFieldNames.Select(name => $"`{name}`"));
                summary.Errors.Add($"{wordFile.Name} has missing data for: {string.Join(", ", missingFieldNames)}");
                report.AddLine($"- Missing data: {missing}");
            }
        }
        catch (Exception ex)
        {
            summary.Errors.Add($"Word verification failed for {wordFile.Name}: {ex.Message}");
            report.AddLine($"- Failed: {ex.GetType().Name}: {ex.Message}");
        }
    }

    private static void VerifyFormatMatrix(
        IReadOnlyList<FileInfo> wordFiles,
        string outputDirectory,
        MarkdownReport report,
        VerificationSummary summary)
    {
        report.AddSection("Format Matrix On Real DOCX");
        FileInfo? docx = wordFiles.FirstOrDefault(file =>
            file.Extension.Equals(".docx", StringComparison.OrdinalIgnoreCase));
        if (docx == null)
        {
            summary.Warnings.Add("Format matrix skipped: no real DOCX source was found.");
            report.AddLine("- Skipped: no real DOCX source was found.");
            return;
        }

        FormatCase[] cases =
        [
            new("H2_FORMAT_VN", "#.##vn", ["1234567"], "#.##VN", "1.234.567"),
            new("H2_FORMAT_EN", "#.###en", ["1234567"], "#.###EN", "1,234,567"),
            new("H2_FORMAT_DECIMAL_VN", "#.###,00vn", ["1234567.89"], "#.###,00VN", "1.234.567,89"),
            new("H2_FORMAT_DATE", "dd/mm/yyyy", ["2026-07-09"], "DD/MM/YYYY", "09/07/2026"),
            new("H2_FORMAT_UPPER", "upper", ["Tiếng Việt"], "UPPER", "TIẾNG VIỆT"),
            new("H2_FORMAT_COMPOSITE", "rutgon0,#.###vn", ["unused", "1234567"], "RUTGON0,#.###VN", "1.234.567")
        ];

        try
        {
            string sourcePath = Path.Combine(outputDirectory, "format-matrix-source.docx");
            string destinationPath = Path.Combine(outputDirectory, "format-matrix-updated.docx");
            File.Copy(docx.FullName, sourcePath, true);
            AppendFormatFields(sourcePath, cases);

            var values = new FieldValueMap(cases.Select(item =>
                new KeyValuePair<string, IReadOnlyList<string>>(item.Name, item.Values)));
            DocumentUpdateResult result = DocxService.UpdateFields(sourcePath, destinationPath, values);
            ValidateDocx(destinationPath);

            foreach (FormatCase item in cases)
            {
                FieldUpdateResult? update = result.Results.LastOrDefault(candidate =>
                    candidate.Field.Name.Equals(item.Name, StringComparison.OrdinalIgnoreCase));
                string actualFormat = update?.Field.Format ?? string.Empty;
                string actualValue = update?.NewValue ?? string.Empty;
                bool passed = update?.Updated == true &&
                              actualFormat == item.ExpectedFormat &&
                              actualValue == item.ExpectedValue;
                report.AddLine(
                    $"- `{item.InputFormat}` -> `{actualFormat}` -> `{actualValue}`: " +
                    (passed ? "PASS" : "FAIL"));

                if (!passed)
                {
                    summary.Errors.Add(
                        $"Format matrix failed for {item.InputFormat}: expected {item.ExpectedFormat} / " +
                        $"{item.ExpectedValue}, got {actualFormat} / {actualValue}.");
                }
            }

            report.AddLine($"- Source: `{sourcePath}`");
            report.AddLine($"- Output: `{destinationPath}`");
        }
        catch (Exception ex)
        {
            summary.Errors.Add($"Format matrix failed: {ex.Message}");
            report.AddLine($"- Failed: {ex.GetType().Name}: {ex.Message}");
        }
    }

    private static void AppendFormatFields(string path, IEnumerable<FormatCase> cases)
    {
        using WordprocessingDocument document = WordprocessingDocument.Open(path, true);
        Body body = document.MainDocumentPart?.Document?.Body
                    ?? throw new InvalidDataException("Real DOCX source is missing its document body.");
        SectionProperties? sectionProperties = body.Elements<SectionProperties>().LastOrDefault();

        foreach (FormatCase item in cases)
        {
            var field = new SimpleField(
                new Run(new Text("H2_FORMAT_PENDING")))
            {
                Instruction = $" MERGEFIELD {item.Name} \\@ \"{item.InputFormat}\" "
            };
            var paragraph = new Paragraph(field);
            if (sectionProperties != null)
                body.InsertBefore(paragraph, sectionProperties);
            else
                body.Append(paragraph);
        }

        document.MainDocumentPart!.Document.Save();
    }

    private static string CopyWordFileForVerification(FileInfo wordFile, string outputDirectory)
    {
        string sourceCopyPath = Path.Combine(
            outputDirectory,
            $"{Path.GetFileNameWithoutExtension(wordFile.Name)}_source{wordFile.Extension}");
        File.Copy(wordFile.FullName, sourceCopyPath, true);
        return sourceCopyPath;
    }

    private static IReadOnlyList<MergeField> ReadWordFields(string path)
    {
        string extension = Path.GetExtension(path);
        if (extension.Equals(".docx", StringComparison.OrdinalIgnoreCase))
            return DocxService.ReadFields(path).Select(field => field.Field).ToArray();

        if (!OperatingSystem.IsWindows())
            throw new PlatformNotSupportedException("Legacy .doc verification requires Windows Word COM.");

        return ReadWordFieldsWithCom(path);
    }

    private static DocumentUpdateResult UpdateWordFile(string sourcePath, string destinationPath, FieldValueMap values)
    {
        string extension = Path.GetExtension(sourcePath);
        if (extension.Equals(".docx", StringComparison.OrdinalIgnoreCase))
            return new OfflineWordIntegration().UpdateDocument(sourcePath, destinationPath, values);

        if (!OperatingSystem.IsWindows())
            throw new PlatformNotSupportedException("Legacy .doc update requires Windows Word COM.");

        return new WindowsWordComIntegration(new TraceAppLogger())
            .UpdateDocument(sourcePath, destinationPath, values);
    }

    private static IReadOnlyList<MergeField> ReadWordFieldsWithCom(string path)
    {
        if (!OperatingSystem.IsWindows())
            throw new PlatformNotSupportedException("Legacy .doc verification requires Windows Word COM.");

        Type wordType = Type.GetTypeFromProgID("Word.Application")
            ?? throw new InvalidOperationException("Microsoft Word COM automation is not registered on this machine.");

        object? wordObject = null;
        object? documentObject = null;
        var fields = new List<MergeField>();

        try
        {
            wordObject = Activator.CreateInstance(wordType)
                ?? throw new InvalidOperationException("Could not start Microsoft Word through COM automation.");

            dynamic word = wordObject;
            word.Visible = false;
            word.DisplayAlerts = 0;
            dynamic document = word.Documents.Open(Path.GetFullPath(path), ReadOnly: true, Visible: false);
            documentObject = document;

            if (!ReadStoryRangeFields(document, fields))
                ReadRangeFields(document.Fields, "body", fields);
        }
        finally
        {
            CloseDocument(documentObject);
            QuitWord(wordObject);
            ReleaseComObject(documentObject);
            ReleaseComObject(wordObject);
        }

        return fields;
    }

    private static bool ReadStoryRangeFields(dynamic document, List<MergeField> fields)
    {
        try
        {
            foreach (dynamic storyRange in document.StoryRanges)
            {
                dynamic? current = storyRange;
                while (current != null)
                {
                    ReadRangeFields(current.Fields, "story", fields);
                    try
                    {
                        current = current.NextStoryRange;
                    }
                    catch (Exception ex) when (ex is RuntimeBinderException or COMException)
                    {
                        current = null;
                    }
                }
            }

            return true;
        }
        catch (Exception ex) when (ex is RuntimeBinderException or COMException)
        {
            return false;
        }
    }

    private static void ReadRangeFields(dynamic wordFields, string location, List<MergeField> fields)
    {
        foreach (dynamic field in wordFields)
        {
            string rawCode = Convert.ToString(field.Code.Text) ?? string.Empty;
            MergeFieldParseResult parse = MergeFieldCodeParser.Parse(rawCode);
            if (parse.IsMergeField)
                fields.Add(parse.ToMergeField(location));
        }
    }

    private static WorkbookCandidate SelectBestSheet(IReadOnlyList<WorkbookCandidate> sheets, IReadOnlyList<MergeField> fields)
    {
        if (sheets.Count == 0)
            throw new InvalidOperationException("No workbook sheet was loaded.");

        return sheets
            .OrderByDescending(candidate => CountMatches(candidate.Sheet.FieldValues, fields))
            .ThenBy(candidate => candidate.Workbook.Name, StringComparer.OrdinalIgnoreCase)
            .ThenBy(candidate => candidate.Sheet.Name, StringComparer.OrdinalIgnoreCase)
            .First();
    }

    private static int CountMatches(FieldValueMap values, IReadOnlyList<MergeField> fields)
        => fields.Count(field => values.TryGetValues(field.Name, out IReadOnlyList<string>? fieldValues) && fieldValues.Count > 0);

    private static void ValidateDocx(string path)
    {
        using WordprocessingDocument document = WordprocessingDocument.Open(path, false);
        if (document.MainDocumentPart?.Document == null)
            throw new InvalidDataException("Updated document is missing the main document part.");
    }

    private static bool IsSupportedWordFile(string path)
    {
        string extension = Path.GetExtension(path);
        return extension.Equals(".docx", StringComparison.OrdinalIgnoreCase) ||
               extension.Equals(".doc", StringComparison.OrdinalIgnoreCase);
    }

    private static bool IsOfficeTempFile(string path)
        => Path.GetFileName(path).StartsWith("~$", StringComparison.Ordinal);

    private static void CloseDocument(object? document)
    {
        if (document == null)
            return;

        try
        {
            dynamic typedDocument = document;
            typedDocument.Close(SaveChanges: false);
        }
        catch (Exception ex) when (ex is RuntimeBinderException or COMException)
        {
        }
    }

    private static void QuitWord(object? word)
    {
        if (word == null)
            return;

        try
        {
            dynamic typedWord = word;
            typedWord.Quit(SaveChanges: false);
        }
        catch (Exception ex) when (ex is RuntimeBinderException or COMException)
        {
        }
    }

    private static void ReleaseComObject(object? instance)
    {
        if (!OperatingSystem.IsWindows() || instance == null || !Marshal.IsComObject(instance))
            return;

        try
        {
            Marshal.FinalReleaseComObject(instance);
        }
        catch (COMException)
        {
        }
    }
}

internal sealed record WorkbookCandidate(FileInfo Workbook, WorkbookSheetData Sheet);

internal sealed record FormatCase(
    string Name,
    string InputFormat,
    IReadOnlyList<string> Values,
    string ExpectedFormat,
    string ExpectedValue);

internal sealed class VerificationSummary
{
    public List<string> Errors { get; } = [];

    public List<string> Warnings { get; } = [];
}

internal sealed class VerifierOptions
{
    private VerifierOptions(string testDirectory, string outputDirectory)
    {
        TestDirectory = testDirectory;
        OutputDirectory = outputDirectory;
    }

    public string TestDirectory { get; }

    public string OutputDirectory { get; }

    public static VerifierOptions Parse(string[] args)
    {
        string root = FindRepositoryRoot();
        string testDirectory = Path.Combine(root, "Test");
        string outputDirectory = Path.Combine(
            root,
            "H2.Ver2",
            "artifacts",
            "real-file-verification",
            DateTime.Now.ToString("yyyyMMdd-HHmmss"));

        for (int i = 0; i < args.Length; i++)
        {
            if (args[i].Equals("--test-dir", StringComparison.OrdinalIgnoreCase) && i + 1 < args.Length)
                testDirectory = args[++i];
            else if (args[i].Equals("--output-dir", StringComparison.OrdinalIgnoreCase) && i + 1 < args.Length)
                outputDirectory = args[++i];
        }

        return new VerifierOptions(
            Path.GetFullPath(testDirectory),
            Path.GetFullPath(outputDirectory));
    }

    private static string FindRepositoryRoot()
    {
        string current = AppContext.BaseDirectory;
        while (!string.IsNullOrWhiteSpace(current))
        {
            if (Directory.Exists(Path.Combine(current, "H2.Ver2")) && Directory.Exists(Path.Combine(current, "Test")))
                return current;

            DirectoryInfo? parent = Directory.GetParent(current);
            if (parent == null)
                break;

            current = parent.FullName;
        }

        return Directory.GetCurrentDirectory();
    }
}

internal sealed class MarkdownReport
{
    private readonly List<string> _lines = [];

    public void AddTitle(string title)
        => _lines.Add($"# {title}");

    public void AddSection(string title)
    {
        _lines.Add(string.Empty);
        _lines.Add($"## {title}");
    }

    public void AddLine(string line)
        => _lines.Add(line);

    public override string ToString()
        => string.Join(Environment.NewLine, _lines) + Environment.NewLine;
}
