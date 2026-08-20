using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using DocumentFormat.OpenXml.Wordprocessing;
using H2.Documents;
using Xunit;

namespace H2.Documents.Tests;

public sealed class OpenXmlWorkbookReaderTests
{
    [Fact]
    public void GetSheetNames_ReadsDldaWorkbook()
    {
        using TestFixture fixture = TestFixture.Create();

        IReadOnlyList<string> names = new OpenXmlWorkbookReader().GetSheetNames(fixture.WorkbookPath);

        Assert.Equal(["TTC"], names);
    }

    [Fact]
    public void ReadSheet_BuildsFieldValueMap()
    {
        using TestFixture fixture = TestFixture.Create();

        WorkbookSheetData sheet = new OpenXmlWorkbookReader().ReadSheet(fixture.WorkbookPath, "TTC");

        Assert.True(sheet.FieldValues.TryGetValues("TenDuAn", out IReadOnlyList<string> values));
        Assert.Equal("Project H2", values[0]);
    }

    [Fact]
    public void ReadAndSaveTable_PreservesFrozenRowsAndColumns()
    {
        using TestFixture fixture = TestFixture.Create();
        using (SpreadsheetDocument document = SpreadsheetDocument.Open(fixture.WorkbookPath, true))
        {
            Worksheet worksheet = document.WorkbookPart!.WorksheetParts.Single().Worksheet!;
            var sheetViews = new SheetViews(new SheetView(
                new Pane
                {
                    State = PaneStateValues.Frozen,
                    VerticalSplit = 2D,
                    HorizontalSplit = 1D,
                    TopLeftCell = "B3",
                    ActivePane = PaneValues.BottomRight
                })
            {
                WorkbookViewId = 0U
            });
            worksheet.InsertBefore(sheetViews, worksheet.GetFirstChild<SheetData>());
            worksheet.Save();
        }

        var reader = new OpenXmlWorkbookReader();
        WorkbookTableData table = reader.ReadTable(fixture.WorkbookPath, "TTC");

        Assert.Equal(new WorkbookFreezePane(2, 1, "B3"), table.FreezePane);

        reader.SaveTable(fixture.WorkbookPath, "TTC", table);
        Assert.Equal(new WorkbookFreezePane(2, 1, "B3"),
            reader.ReadTable(fixture.WorkbookPath, "TTC").FreezePane);
    }

    [Fact]
    public void ReadTable_DecodesExcelEscapedLineBreaksAndPreservesLiteralEscapeText()
    {
        using TestFixture fixture = TestFixture.Create();
        using (SpreadsheetDocument document = SpreadsheetDocument.Open(fixture.WorkbookPath, true))
        {
            Worksheet worksheet = document.WorkbookPart!.WorksheetParts.Single().Worksheet!;
            Cell valueCell = worksheet.Descendants<Cell>()
                .Single(cell => cell.CellReference?.Value == "B2");
            valueCell.CellValue = new CellValue("Line 1_x000d__x000a_Line 2");
            valueCell.DataType = CellValues.String;

            Cell literalCell = worksheet.Descendants<Cell>()
                .Single(cell => cell.CellReference?.Value == "C2");
            literalCell.CellValue = new CellValue("Literal _x005F_x000D_ marker");
            literalCell.DataType = CellValues.String;
            worksheet.Save();
        }

        WorkbookTableData table = new OpenXmlWorkbookReader().ReadTable(fixture.WorkbookPath, "TTC");

        Assert.Equal($"Line 1{Environment.NewLine}Line 2", table.Rows[0][1]);
        Assert.Equal("Literal _x000D_ marker", table.Rows[0][2]);
    }

    [Fact]
    public void SaveTable_RoundTripsDecodedMultilineText()
    {
        using TestFixture fixture = TestFixture.Create();
        var reader = new OpenXmlWorkbookReader();
        WorkbookTableData table = reader.ReadTable(fixture.WorkbookPath, "TTC");
        List<List<string>> editedRows = table.Rows.Select(row => row.ToList()).ToList();
        editedRows[0][1] = $"Line 1{Environment.NewLine}Line 2";

        reader.SaveTable(
            fixture.WorkbookPath,
            "TTC",
            table with { Rows = editedRows.Select(row => (IReadOnlyList<string>)row).ToList() });

        WorkbookTableData saved = reader.ReadTable(fixture.WorkbookPath, "TTC");
        Assert.Equal($"Line 1{Environment.NewLine}Line 2", saved.Rows[0][1]);
    }

    [Fact]
    public void SaveTable_WritesEditedCellBackToDldaWorkbook()
    {
        using TestFixture fixture = TestFixture.Create();
        var reader = new OpenXmlWorkbookReader();
        WorkbookTableData table = reader.ReadTable(fixture.WorkbookPath, "TTC");
        List<List<string>> editedRows = table.Rows.Select(row => row.ToList()).ToList();
        editedRows[0][1] = "Edited Project";

        reader.SaveTable(
            fixture.WorkbookPath,
            "TTC",
            new WorkbookTableData(table.Name, table.Headers, editedRows.Select(row => (IReadOnlyList<string>)row).ToList()));

        WorkbookSheetData updated = reader.ReadSheet(fixture.WorkbookPath, "TTC");

        Assert.True(updated.FieldValues.TryGetValues("TenDuAn", out IReadOnlyList<string> values));
        Assert.Equal("Edited Project", values[0]);
    }

    [Fact]
    public void SaveTable_PreservesFormulaAndCellStyle()
    {
        using TestFixture fixture = TestFixture.Create();
        using (SpreadsheetDocument document = SpreadsheetDocument.Open(fixture.WorkbookPath, true))
        {
            WorksheetPart worksheetPart = document.WorkbookPart!.WorksheetParts.Single();
            Cell formulaCell = worksheetPart.Worksheet!.Descendants<Cell>()
                .Single(cell => cell.CellReference?.Value == "C2");
            formulaCell.CellFormula = new CellFormula("UPPER(B2)");
            formulaCell.CellValue = new CellValue("PROJECT H2");
            formulaCell.DataType = CellValues.String;
            formulaCell.StyleIndex = 5;
            Row formulaRow = worksheetPart.Worksheet.Descendants<Row>()
                .Single(row => row.RowIndex?.Value == 2);
            formulaRow.Height = 42;
            formulaRow.CustomHeight = true;
            SheetData sheetData = worksheetPart.Worksheet.GetFirstChild<SheetData>()!;
            worksheetPart.Worksheet.InsertBefore(
                new DocumentFormat.OpenXml.Spreadsheet.Columns(
                    new DocumentFormat.OpenXml.Spreadsheet.Column
                    {
                        Min = 1,
                        Max = 1,
                        Width = 20,
                        CustomWidth = true
                    }),
                sheetData);
            worksheetPart.Worksheet.Save();
        }

        var reader = new OpenXmlWorkbookReader();
        WorkbookTableData table = reader.ReadTable(fixture.WorkbookPath, "TTC");
        Assert.Equal((uint)5, table.CellFormats![1][2]!.StyleIndex);
        Assert.Equal(145d, table.ColumnWidths![0]!.Value);
        Assert.Equal(56d, table.RowHeights![1]!.Value);
        List<List<string>> editedRows = table.Rows.Select(row => row.ToList()).ToList();
        editedRows[1][1] = "2026-07-30";

        reader.SaveTable(
            fixture.WorkbookPath,
            "TTC",
            table with { Rows = editedRows.Select(row => (IReadOnlyList<string>)row).ToList() });

        WorkbookTableData saved = reader.ReadTable(fixture.WorkbookPath, "TTC");
        Assert.Equal("UPPER(B2)", saved.Formulas![1][2]);
        Assert.Equal((uint)5, saved.CellFormats![1][2]!.StyleIndex);
        Assert.Equal(145d, saved.ColumnWidths![0]!.Value);
        Assert.Equal(56d, saved.RowHeights![1]!.Value);

        using SpreadsheetDocument verification = SpreadsheetDocument.Open(fixture.WorkbookPath, false);
        Cell savedFormulaCell = verification.WorkbookPart!.WorksheetParts.Single().Worksheet!
            .Descendants<Cell>()
            .Single(cell => cell.CellReference?.Value == "C2");
        Assert.Equal("UPPER(B2)", savedFormulaCell.CellFormula?.Text);
        Assert.Equal((uint)5, savedFormulaCell.StyleIndex?.Value);
    }

    [Fact]
    public void ApplyCellEdits_PreservesStyleAndWritesTextNumberAndFormula()
    {
        using TestFixture fixture = TestFixture.Create();
        using (SpreadsheetDocument document = SpreadsheetDocument.Open(fixture.WorkbookPath, true))
        {
            Worksheet setupWorksheet = document.WorkbookPart!.WorksheetParts.Single().Worksheet!;
            Cell styledCell = setupWorksheet
                .Descendants<Cell>()
                .Single(cell => cell.CellReference?.Value == "B2");
            styledCell.StyleIndex = 5;
            setupWorksheet.Save();
        }

        var reader = new OpenXmlWorkbookReader();
        reader.ApplyCellEdits(
            fixture.WorkbookPath,
            [
                new WorkbookCellEdit("TTC", "$B$2", "Edited Project"),
                new WorkbookCellEdit("TTC", "C2", "13,95"),
                new WorkbookCellEdit("TTC", "C3", "=UPPER(B2)", "EDITED PROJECT")
            ]);

        using SpreadsheetDocument verification = SpreadsheetDocument.Open(fixture.WorkbookPath, false);
        Worksheet worksheet = verification.WorkbookPart!.WorksheetParts.Single().Worksheet!;
        Cell textCell = worksheet.Descendants<Cell>().Single(cell => cell.CellReference?.Value == "B2");
        Cell numberCell = worksheet.Descendants<Cell>().Single(cell => cell.CellReference?.Value == "C2");
        Cell formulaCell = worksheet.Descendants<Cell>().Single(cell => cell.CellReference?.Value == "C3");

        Assert.Equal((uint)5, textCell.StyleIndex?.Value);
        Assert.Equal("Edited Project", textCell.InlineString?.InnerText);
        Assert.Null(numberCell.DataType);
        Assert.Equal("13.95", numberCell.CellValue?.Text);
        Assert.Equal("UPPER(B2)", formulaCell.CellFormula?.Text);
        Assert.Equal("EDITED PROJECT", formulaCell.CellValue?.Text);
        Assert.True(verification.WorkbookPart!.Workbook!.CalculationProperties?.ForceFullCalculation?.Value);
    }

    [Fact]
    public void ApplyCellEditsStreaming_CreatesMissingCellsAndRowsInOrder()
    {
        using TestFixture fixture = TestFixture.Create();
        var reader = new OpenXmlWorkbookReader();

        reader.ApplyCellEdits(
            fixture.WorkbookPath,
            [
                new WorkbookCellEdit("TTC", "E2", "new column"),
                new WorkbookCellEdit("TTC", "B8", "new row")
            ]);

        WorkbookTableData table = reader.ReadTable(fixture.WorkbookPath, "TTC");
        Assert.Equal("new column", table.Rows[0][4]);
        Assert.Equal("new row", table.Rows[6][1]);

        using SpreadsheetDocument verification = SpreadsheetDocument.Open(fixture.WorkbookPath, false);
        uint[] rowIndexes = verification.WorkbookPart!.WorksheetParts.Single().Worksheet!
            .GetFirstChild<SheetData>()!
            .Elements<Row>()
            .Select(row => row.RowIndex!.Value)
            .ToArray();
        Assert.Equal([1U, 2U, 3U, 4U, 5U, 8U], rowIndexes);
    }

    [Fact]
    public void ApplyCellFormats_PersistsHomeFormattingWithoutChangingValue()
    {
        using TestFixture fixture = TestFixture.Create();
        var reader = new OpenXmlWorkbookReader();

        reader.ApplyCellFormats(
            fixture.WorkbookPath,
            [
                new WorkbookCellFormatEdit(
                    "TTC",
                    "B2",
                    FontName: "Courier New",
                    FontSize: 14,
                    FontColor: "#1565C0",
                    FillColor: "#FFF2CC",
                    HorizontalAlignment: "center",
                    VerticalAlignment: "top",
                    NumberFormat: "#,##0.00",
                    ToggleBold: true,
                    ToggleItalic: true,
                    ToggleUnderline: true,
                    ToggleStrike: true,
                    ToggleWrapText: true)
            ]);

        WorkbookTableData saved = reader.ReadTable(fixture.WorkbookPath, "TTC");
        WorkbookCellFormat format = saved.CellFormats![1][1]!;
        Assert.Equal("Project H2", saved.Rows[0][1]);
        Assert.Equal("Courier New", format.FontName);
        Assert.Equal(14, format.FontSize);
        Assert.Equal("#1565C0", format.FontColor);
        Assert.Equal("#FFF2CC", format.FillColor);
        Assert.Equal("center", format.HorizontalAlignment);
        Assert.Equal("top", format.VerticalAlignment);
        Assert.Equal("#,##0.00", format.NumberFormat);
        Assert.True(format.Bold);
        Assert.True(format.Italic);
        Assert.True(format.Underline);
        Assert.True(format.Strike);
        Assert.True(format.WrapText);
    }

    [Fact]
    public void ReadAndSaveTables_RoundTripsMultipleSheetsInOneOperation()
    {
        using TestFixture fixture = TestFixture.Create();
        using (SpreadsheetDocument document = SpreadsheetDocument.Open(fixture.WorkbookPath, true))
        {
            WorkbookPart workbookPart = document.WorkbookPart!;
            Workbook workbook = workbookPart.Workbook!;
            WorksheetPart secondPart = workbookPart.AddNewPart<WorksheetPart>();
            secondPart.Worksheet = new Worksheet(new SheetData(
                TestFixture.CreateWorkbookRow(1, "Field", "Value"),
                TestFixture.CreateWorkbookRow(2, "DiaDiem", "Ha Noi")));
            workbook.Sheets!.Append(new Sheet
            {
                Id = workbookPart.GetIdOfPart(secondPart),
                SheetId = 2,
                Name = "DL"
            });
            workbook.Save();
        }

        var reader = new OpenXmlWorkbookReader();
        IReadOnlyList<WorkbookTableData> tables = reader.ReadTables(fixture.WorkbookPath);
        Assert.Equal(["TTC", "DL"], tables.Select(table => table.Name));

        IReadOnlyList<WorkbookTableData> edited = tables.Select(table =>
        {
            List<IReadOnlyList<string>> rows = table.Rows
                .Select(row => (IReadOnlyList<string>)row.ToList())
                .ToList();
            rows[0] = rows[0].Select((value, index) => index == 1 ? value + " - edited" : value).ToList();
            return table with { Rows = rows };
        }).ToList();
        reader.SaveTables(fixture.WorkbookPath, edited);

        IReadOnlyList<WorkbookTableData> saved = reader.ReadTables(fixture.WorkbookPath);
        Assert.Equal("Project H2 - edited", saved.Single(table => table.Name == "TTC").Rows[0][1]);
        Assert.Equal("Ha Noi - edited", saved.Single(table => table.Name == "DL").Rows[0][1]);
    }

    [Fact]
    public void AddWorksheet_CreatesUniqueBlankSheetsThatRoundTrip()
    {
        using TestFixture fixture = TestFixture.Create();
        var reader = new OpenXmlWorkbookReader();

        string first = reader.AddWorksheet(fixture.WorkbookPath);
        string second = reader.AddWorksheet(fixture.WorkbookPath);

        Assert.Equal("Sheet1", first);
        Assert.Equal("Sheet2", second);
        Assert.Equal(["TTC", "Sheet1", "Sheet2"], reader.GetSheetNames(fixture.WorkbookPath));
        Assert.Empty(reader.ReadTable(fixture.WorkbookPath, "Sheet2").Rows);
    }

    [Fact]
    public void ApplySheetLayouts_RoundTripsNativeGridColumnAndRowSizes()
    {
        using TestFixture fixture = TestFixture.Create();
        var reader = new OpenXmlWorkbookReader();

        reader.ApplySheetLayouts(
            fixture.WorkbookPath,
            [new WorkbookSheetLayoutEdit("TTC", [92, 318, 144], [24, 67, 31])]);

        WorkbookTableData table = reader.ReadTable(fixture.WorkbookPath, "TTC");
        Assert.Equal(92, table.ColumnWidths![0]!.Value, 1);
        Assert.Equal(318, table.ColumnWidths[1]!.Value, 1);
        Assert.Equal(67, table.RowHeights![1]!.Value, 1);
    }

    [Fact]
    public void ApplySheetLayouts_CanEnableAndDisableFreezePane()
    {
        using TestFixture fixture = TestFixture.Create();
        var reader = new OpenXmlWorkbookReader();

        reader.ApplySheetLayouts(
            fixture.WorkbookPath,
            [new WorkbookSheetLayoutEdit(
                "TTC",
                [],
                [],
                new WorkbookFreezePane(1, 1),
                UpdateFreezePane: true)]);

        Assert.Equal(
            new WorkbookFreezePane(1, 1, "B2"),
            reader.ReadTable(fixture.WorkbookPath, "TTC").FreezePane);

        reader.ApplySheetLayouts(
            fixture.WorkbookPath,
            [new WorkbookSheetLayoutEdit("TTC", [], [], null, UpdateFreezePane: true)]);

        Assert.Null(reader.ReadTable(fixture.WorkbookPath, "TTC").FreezePane);
    }

    [Fact]
    public void ApplyCellFormats_AbsoluteStateCanTurnHomeFormattingOff()
    {
        using TestFixture fixture = TestFixture.Create();
        var reader = new OpenXmlWorkbookReader();
        reader.ApplyCellFormats(
            fixture.WorkbookPath,
            [new WorkbookCellFormatEdit(
                "TTC",
                "B2",
                ToggleBold: true,
                ToggleItalic: true,
                ToggleUnderline: true,
                ToggleStrike: true,
                ToggleWrapText: true)]);

        reader.ApplyCellFormats(
            fixture.WorkbookPath,
            [new WorkbookCellFormatEdit(
                "TTC",
                "B2",
                Bold: false,
                Italic: false,
                Underline: false,
                Strike: false,
                WrapText: false)]);

        WorkbookCellFormat format = reader.ReadTable(fixture.WorkbookPath, "TTC").CellFormats![1][1]!;
        Assert.False(format.Bold);
        Assert.False(format.Italic);
        Assert.False(format.Underline);
        Assert.False(format.Strike);
        Assert.False(format.WrapText);
    }

    [Fact]
    public void ReadTable_IgnoresFarStyleOnlyCellsWithoutRemovingThemOnTargetedSave()
    {
        using TestFixture fixture = TestFixture.Create();
        using (SpreadsheetDocument document = SpreadsheetDocument.Open(fixture.WorkbookPath, true))
        {
            Worksheet worksheet = document.WorkbookPart!.WorksheetParts.Single().Worksheet!;
            Row row = worksheet.GetFirstChild<SheetData>()!
                .Elements<Row>()
                .Single(item => item.RowIndex?.Value == 4);
            row.Append(new Cell
            {
                CellReference = "XFD4",
                StyleIndex = 5
            });
            worksheet.Save();
        }

        var reader = new OpenXmlWorkbookReader();
        WorkbookTableData table = reader.ReadTable(fixture.WorkbookPath, "TTC");

        Assert.Equal(3, table.Headers.Count);
        Assert.All(table.Rows, row => Assert.Equal(3, row.Count));

        reader.ApplyChanges(
            fixture.WorkbookPath,
            [new WorkbookCellEdit("TTC", "B2", "Edited")],
            [],
            []);

        using SpreadsheetDocument verification = SpreadsheetDocument.Open(fixture.WorkbookPath, false);
        Cell styleOnlyCell = verification.WorkbookPart!.WorksheetParts.Single().Worksheet!
            .Descendants<Cell>()
            .Single(item => item.CellReference?.Value == "XFD4");
        Assert.Equal((uint)5, styleOnlyCell.StyleIndex?.Value);
        Assert.Null(styleOnlyCell.CellValue);
    }

    [Fact]
    public void FormulaCacheSynchronizer_UpdatesResultWithoutChangingTargetFormula()
    {
        using TestFixture fixture = TestFixture.Create();
        string calculatedPath = Path.Combine(fixture.Root, "calculated.xlsx");
        File.Copy(fixture.WorkbookPath, calculatedPath);
        SetFormulaCache(fixture.WorkbookPath, "UPPER(B2)", "OLD CACHE");
        SetFormulaCache(calculatedPath, "LOWER(B2)", "new cache");

        int updated = new OpenXmlFormulaCacheSynchronizer()
            .CopyFormulaCaches(calculatedPath, fixture.WorkbookPath);

        using SpreadsheetDocument verification = SpreadsheetDocument.Open(fixture.WorkbookPath, false);
        Cell cell = verification.WorkbookPart!.WorksheetParts.Single().Worksheet!
            .Descendants<Cell>()
            .Single(item => item.CellReference?.Value == "C2");
        Assert.Equal(1, updated);
        Assert.Equal("UPPER(B2)", cell.CellFormula?.Text);
        Assert.Equal("new cache", cell.CellValue?.Text);
    }

    private static void SetFormulaCache(string path, string formula, string value)
    {
        using SpreadsheetDocument document = SpreadsheetDocument.Open(path, true);
        Cell cell = document.WorkbookPart!.WorksheetParts.Single().Worksheet!
            .Descendants<Cell>()
            .Single(item => item.CellReference?.Value == "C2");
        cell.CellFormula = new CellFormula(formula);
        cell.CellValue = new CellValue(value);
        cell.DataType = CellValues.String;
        document.WorkbookPart.WorksheetParts.Single().Worksheet!.Save();
    }
}

public sealed class OpenXmlDocxMergeFieldServiceTests
{
    [Fact]
    public void ReadFields_ReadsBodyHeaderAndFooter()
    {
        using TestFixture fixture = TestFixture.Create();

        IReadOnlyList<DocumentMergeField> fields = new OpenXmlDocxMergeFieldService().ReadFields(fixture.DocxPath);

        Assert.Equal(4, fields.Count);
        Assert.Contains(fields, x => x.Location == "body" && x.Field.Name == "TenDuAn");
        Assert.Contains(fields, x => x.Location.StartsWith("header:") && x.Field.Name == "HeaderField");
        Assert.Contains(fields, x => x.Location.StartsWith("footer:") && x.Field.Name == "FooterField");
    }

    [Fact]
    public void UpdateFields_UpdatesBodyHeaderAndFooter()
    {
        using TestFixture fixture = TestFixture.Create();
        WorkbookSheetData sheet = new OpenXmlWorkbookReader().ReadSheet(fixture.WorkbookPath, "TTC");

        H2.Core.DocumentUpdateResult result = new OpenXmlDocxMergeFieldService()
            .UpdateFields(fixture.DocxPath, fixture.OutputPath, sheet.FieldValues);

        string text = ReadAllDocxText(fixture.OutputPath);
        Assert.Equal(4, result.UpdatedFields);
        Assert.Contains("Project H2", text);
        Assert.Contains("29", text);
        Assert.Contains("Header OK", text);
        Assert.Contains("Footer OK", text);
    }

    [Fact]
    public void UpdateFields_CanReadSourceWhileWordKeepsFileOpenForSharing()
    {
        using TestFixture fixture = TestFixture.Create();
        WorkbookSheetData sheet = new OpenXmlWorkbookReader().ReadSheet(fixture.WorkbookPath, "TTC");

        using FileStream lockLikeWord = new(
            fixture.DocxPath,
            FileMode.Open,
            FileAccess.ReadWrite,
            FileShare.ReadWrite | FileShare.Delete);

        H2.Core.DocumentUpdateResult result = new OpenXmlDocxMergeFieldService()
            .UpdateFields(fixture.DocxPath, fixture.OutputPath, sheet.FieldValues);

        string text = ReadAllDocxText(fixture.OutputPath);
        Assert.Equal(4, result.UpdatedFields);
        Assert.Contains("Project H2", text);
    }

    private static string ReadAllDocxText(string path)
    {
        using WordprocessingDocument document = WordprocessingDocument.Open(path, false);
        MainDocumentPart mainPart = document.MainDocumentPart!;
        var parts = new List<OpenXmlElement>();
        if (mainPart.Document != null)
            parts.Add(mainPart.Document);

        parts.AddRange(mainPart.HeaderParts.Select(x => x.Header).OfType<OpenXmlElement>());
        parts.AddRange(mainPart.FooterParts.Select(x => x.Footer).OfType<OpenXmlElement>());

        return string.Join("|", parts.SelectMany(x => x.Descendants<DocumentFormat.OpenXml.Wordprocessing.Text>()).Select(x => x.Text));
    }
}

internal sealed class TestFixture : IDisposable
{
    private TestFixture(string root)
    {
        Root = root;
        WorkbookPath = Path.Combine(root, "data.dlda");
        DocxPath = Path.Combine(root, "template.docx");
        OutputPath = Path.Combine(root, "updated.docx");
    }

    public string Root { get; }

    public string WorkbookPath { get; }

    public string DocxPath { get; }

    public string OutputPath { get; }

    public static TestFixture Create()
    {
        string root = Path.Combine(Path.GetTempPath(), "h2-documents-tests-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);

        var fixture = new TestFixture(root);
        CreateWorkbook(fixture.WorkbookPath);
        CreateDocx(fixture.DocxPath);
        return fixture;
    }

    public void Dispose()
    {
        try { Directory.Delete(Root, true); } catch { }
    }

    private static void CreateWorkbook(string path)
    {
        using SpreadsheetDocument document = SpreadsheetDocument.Create(path, SpreadsheetDocumentType.Workbook);
        WorkbookPart workbookPart = document.AddWorkbookPart();
        workbookPart.Workbook = new Workbook();

        WorksheetPart worksheetPart = workbookPart.AddNewPart<WorksheetPart>();
        worksheetPart.Worksheet = new Worksheet(new SheetData(
            CreateRow(1, "Field", "Value", "Short"),
            CreateRow(2, "TenDuAn", "Project H2", "H2"),
            CreateRow(3, "Ngay", "2026-07-29", ""),
            CreateRow(4, "HeaderField", "Header OK", ""),
            CreateRow(5, "FooterField", "Footer OK", "")));

        Sheets sheets = workbookPart.Workbook.AppendChild(new Sheets());
        sheets.Append(new Sheet
        {
            Id = workbookPart.GetIdOfPart(worksheetPart),
            SheetId = 1,
            Name = "TTC"
        });

        workbookPart.Workbook.Save();
    }

    internal static Row CreateWorkbookRow(uint rowIndex, params string[] values)
    {
        var row = new Row { RowIndex = rowIndex };
        for (int i = 0; i < values.Length; i++)
        {
            row.Append(new Cell
            {
                CellReference = $"{ColumnName(i)}{rowIndex}",
                DataType = CellValues.String,
                CellValue = new CellValue(values[i])
            });
        }

        return row;
    }

    private static Row CreateRow(uint rowIndex, params string[] values)
        => CreateWorkbookRow(rowIndex, values);

    private static string ColumnName(int zeroBasedIndex)
    {
        int dividend = zeroBasedIndex + 1;
        string name = string.Empty;

        while (dividend > 0)
        {
            int modulo = (dividend - 1) % 26;
            name = Convert.ToChar('A' + modulo) + name;
            dividend = (dividend - modulo) / 26;
        }

        return name;
    }

    private static void CreateDocx(string path)
    {
        using WordprocessingDocument document = WordprocessingDocument.Create(path, WordprocessingDocumentType.Document);
        MainDocumentPart mainPart = document.AddMainDocumentPart();

        HeaderPart headerPart = mainPart.AddNewPart<HeaderPart>();
        headerPart.Header = new DocumentFormat.OpenXml.Wordprocessing.Header(new Paragraph(CreateSimpleField("HeaderField", "old header")));

        FooterPart footerPart = mainPart.AddNewPart<FooterPart>();
        footerPart.Footer = new Footer(new Paragraph(CreateSimpleField("FooterField", "old footer")));

        var body = new Body(
            new Paragraph(CreateSimpleField("TenDuAn", "old project")),
            CreateComplexFieldParagraph("Ngay", "dd", "old day"),
            new SectionProperties(
                new HeaderReference { Type = HeaderFooterValues.Default, Id = mainPart.GetIdOfPart(headerPart) },
                new FooterReference { Type = HeaderFooterValues.Default, Id = mainPart.GetIdOfPart(footerPart) }));

        mainPart.Document = new Document(body);
        mainPart.Document.Save();
        headerPart.Header.Save();
        footerPart.Footer.Save();
    }

    private static SimpleField CreateSimpleField(string name, string result)
    {
        var simple = new SimpleField { Instruction = $" MERGEFIELD {name} " };
        simple.Append(new DocumentFormat.OpenXml.Wordprocessing.Run(new DocumentFormat.OpenXml.Wordprocessing.Text(result)));
        return simple;
    }

    private static Paragraph CreateComplexFieldParagraph(string name, string format, string result)
    {
        return new Paragraph(
            new DocumentFormat.OpenXml.Wordprocessing.Run(new FieldChar { FieldCharType = FieldCharValues.Begin }),
            new DocumentFormat.OpenXml.Wordprocessing.Run(new FieldCode($" MERGEFIELD {name} \\@ \"{format}\" ") { Space = SpaceProcessingModeValues.Preserve }),
            new DocumentFormat.OpenXml.Wordprocessing.Run(new FieldChar { FieldCharType = FieldCharValues.Separate }),
            new DocumentFormat.OpenXml.Wordprocessing.Run(new DocumentFormat.OpenXml.Wordprocessing.Text(result)),
            new DocumentFormat.OpenXml.Wordprocessing.Run(new FieldChar { FieldCharType = FieldCharValues.End }));
    }
}
