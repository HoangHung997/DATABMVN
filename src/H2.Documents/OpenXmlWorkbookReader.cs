using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using H2.Core;
using System.Globalization;
using System.Text.RegularExpressions;

namespace H2.Documents;

public sealed class OpenXmlWorkbookReader : IWorkbookEditor
{
    public IReadOnlyList<string> GetSheetNames(string filePath)
    {
        using SpreadsheetDocument document = SpreadsheetDocument.Open(filePath, false);
        WorkbookPart workbookPart = GetWorkbookPart(document);
        Workbook workbook = GetWorkbook(workbookPart);

        return workbook.Sheets?
            .Elements<Sheet>()
            .Select(sheet => sheet.Name?.Value ?? string.Empty)
            .Where(name => !string.IsNullOrWhiteSpace(name))
            .ToList()
            ?? [];
    }

    public string AddWorksheet(string filePath, string baseName = "Sheet")
    {
        using SpreadsheetDocument document = SpreadsheetDocument.Open(filePath, true);
        WorkbookPart workbookPart = GetWorkbookPart(document);
        Workbook workbook = GetWorkbook(workbookPart);
        Sheets sheets = workbook.Sheets ??= new Sheets();

        var existingNames = sheets.Elements<Sheet>()
            .Select(sheet => sheet.Name?.Value ?? string.Empty)
            .ToHashSet(StringComparer.OrdinalIgnoreCase);
        string normalizedBaseName = string.IsNullOrWhiteSpace(baseName) ? "Sheet" : baseName.Trim();
        int suffix = 1;
        string name;
        do
        {
            name = $"{normalizedBaseName}{suffix++}";
        }
        while (existingNames.Contains(name));

        WorksheetPart worksheetPart = workbookPart.AddNewPart<WorksheetPart>();
        worksheetPart.Worksheet = new Worksheet(new SheetData());
        uint sheetId = sheets.Elements<Sheet>()
            .Select(sheet => sheet.SheetId?.Value ?? 0U)
            .DefaultIfEmpty(0U)
            .Max() + 1;
        sheets.Append(new Sheet
        {
            Id = workbookPart.GetIdOfPart(worksheetPart),
            SheetId = sheetId,
            Name = name
        });

        worksheetPart.Worksheet.Save();
        workbook.Save();
        return name;
    }

    public WorkbookSheetData ReadSheet(string filePath, string? sheetName = null)
    {
        WorkbookTableData table = ReadTable(filePath, sheetName);

        var values = new List<KeyValuePair<string, IReadOnlyList<string>>>();
        foreach (IReadOnlyList<string> row in table.Rows)
        {
            if (row.Count == 0 || string.IsNullOrWhiteSpace(row[0]))
                continue;

            values.Add(new KeyValuePair<string, IReadOnlyList<string>>(row[0], row.Skip(1).ToList()));
        }

        return new WorkbookSheetData(
            table.Name,
            table.Headers,
            table.Rows,
            new FieldValueMap(values));
    }

    public WorkbookTableData ReadTable(string filePath, string? sheetName = null)
    {
        using SpreadsheetDocument document = SpreadsheetDocument.Open(filePath, false);
        WorkbookPart workbookPart = GetWorkbookPart(document);
        Sheet sheet = ResolveSheet(workbookPart, sheetName);
        IReadOnlyList<string>? sharedStrings = BuildSharedStringCache(workbookPart);

        return ReadTable(workbookPart, sheet, sharedStrings);
    }

    public IReadOnlyList<WorkbookTableData> ReadTables(string filePath)
    {
        using SpreadsheetDocument document = SpreadsheetDocument.Open(filePath, false);
        return ReadTables(document);
    }

    public IReadOnlyList<WorkbookTableData> ReadTables(Stream stream)
    {
        using SpreadsheetDocument document = SpreadsheetDocument.Open(stream, false);
        return ReadTables(document);
    }

    private static IReadOnlyList<WorkbookTableData> ReadTables(SpreadsheetDocument document)
    {
        WorkbookPart workbookPart = GetWorkbookPart(document);
        IReadOnlyList<string>? sharedStrings = BuildSharedStringCache(workbookPart);
        IEnumerable<Sheet> sheets = GetWorkbook(workbookPart).Sheets?.Elements<Sheet>()
            ?? throw new InvalidDataException("Workbook has no sheets.");

        return sheets.Select(sheet => ReadTable(workbookPart, sheet, sharedStrings)).ToList();
    }

    private static WorkbookTableData ReadTable(
        WorkbookPart workbookPart,
        Sheet sheet,
        IReadOnlyList<string>? sharedStrings)
    {
        WorksheetPart worksheetPart = (WorksheetPart)workbookPart.GetPartById(sheet.Id!);
        (List<IReadOnlyList<string>> rows,
            List<IReadOnlyList<string?>> formulas,
            List<IReadOnlyList<WorkbookCellFormat?>> cellFormats,
            List<double?> rowHeights,
            IReadOnlyList<double?> columnWidths,
            WorkbookFreezePane? freezePane) = ReadRowsStreaming(workbookPart, worksheetPart, sharedStrings);
        IReadOnlyList<string> headers = rows.Count > 0 ? rows[0] : [];
        List<IReadOnlyList<string>> dataRows = rows.Skip(1).ToList();

        return new WorkbookTableData(
            sheet.Name?.Value ?? string.Empty,
            headers,
            dataRows,
            formulas,
            cellFormats,
            columnWidths,
            rowHeights,
            freezePane);
    }

    private static (
        List<IReadOnlyList<string>> Values,
        List<IReadOnlyList<string?>> Formulas,
        List<IReadOnlyList<WorkbookCellFormat?>> CellFormats,
        List<double?> RowHeights,
        IReadOnlyList<double?> ColumnWidths,
        WorkbookFreezePane? FreezePane) ReadRowsStreaming(
        WorkbookPart workbookPart,
        WorksheetPart worksheetPart,
        IReadOnlyList<string>? sharedStrings)
    {
        var sparseRows = new Dictionary<int, Dictionary<int, MaterializedCell>>();
        var rowHeights = new Dictionary<int, double?>();
        Columns? columns = null;
        SheetViews? sheetViews = null;
        int lastContentRow = 0;
        int lastContentColumn = 0;

        using OpenXmlReader reader = OpenXmlReader.Create(worksheetPart);
        while (reader.Read())
        {
            if (!reader.IsStartElement)
                continue;

            if (reader.ElementType == typeof(Columns))
            {
                columns = reader.LoadCurrentElement() as Columns
                    ?? throw new InvalidDataException("Invalid worksheet columns element.");
                continue;
            }

            if (reader.ElementType == typeof(SheetViews))
            {
                sheetViews = reader.LoadCurrentElement() as SheetViews
                    ?? throw new InvalidDataException("Invalid worksheet views element.");
                continue;
            }

            if (reader.ElementType != typeof(Row))
                continue;

            Row row = reader.LoadCurrentElement() as Row
                ?? throw new InvalidDataException("Invalid worksheet row element.");
            int rowIndex = Math.Max(0, (int)(row.RowIndex?.Value ?? 1U) - 1);
            if (row.Height?.Value is > 0)
                rowHeights[rowIndex] = PointsToPixels(row.Height.Value);

            Dictionary<int, MaterializedCell>? materialized = null;
            foreach (Cell cell in row.Elements<Cell>())
            {
                string? formula = NormalizeFormula(cell.CellFormula?.Text);
                bool hasValue = cell.CellValue != null || cell.InlineString != null;
                if (!hasValue && string.IsNullOrWhiteSpace(formula))
                    continue;

                int columnIndex = GetColumnIndex(cell.CellReference?.Value);
                materialized ??= new Dictionary<int, MaterializedCell>();
                materialized[columnIndex] = new MaterializedCell(
                    GetCellText(cell, sharedStrings),
                    formula,
                    ReadCellFormat(workbookPart, cell.StyleIndex?.Value ?? 0));
                lastContentRow = Math.Max(lastContentRow, rowIndex);
                lastContentColumn = Math.Max(lastContentColumn, columnIndex);
            }

            if (materialized != null)
                sparseRows[rowIndex] = materialized;
        }

        int rowCount = Math.Max(1, lastContentRow + 1);
        int columnCount = Math.Max(1, lastContentColumn + 1);
        var values = new List<IReadOnlyList<string>>(rowCount);
        var formulas = new List<IReadOnlyList<string?>>(rowCount);
        var formats = new List<IReadOnlyList<WorkbookCellFormat?>>(rowCount);
        var heights = new List<double?>(rowCount);
        for (int rowIndex = 0; rowIndex < rowCount; rowIndex++)
        {
            var rowValues = Enumerable.Repeat(string.Empty, columnCount).ToList();
            var rowFormulas = Enumerable.Repeat<string?>(null, columnCount).ToList();
            var rowFormats = Enumerable.Repeat<WorkbookCellFormat?>(null, columnCount).ToList();
            if (sparseRows.TryGetValue(rowIndex, out Dictionary<int, MaterializedCell>? cells))
            {
                foreach ((int columnIndex, MaterializedCell cell) in cells)
                {
                    rowValues[columnIndex] = cell.Value;
                    rowFormulas[columnIndex] = cell.Formula;
                    rowFormats[columnIndex] = cell.Format;
                }
            }

            values.Add(rowValues);
            formulas.Add(rowFormulas);
            formats.Add(rowFormats);
            heights.Add(rowHeights.GetValueOrDefault(rowIndex));
        }

        return (
            values,
            formulas,
            formats,
            heights,
            ReadColumnWidths(columns, columnCount),
            ReadFreezePane(sheetViews));
    }

    private static WorkbookFreezePane? ReadFreezePane(SheetViews? sheetViews)
    {
        Pane? pane = sheetViews?
            .Elements<SheetView>()
            .Select(view => view.Pane)
            .FirstOrDefault(candidate => candidate != null);
        if (pane == null ||
            (pane.State?.Value != PaneStateValues.Frozen &&
             pane.State?.Value != PaneStateValues.FrozenSplit))
        {
            return null;
        }

        int frozenRows = Math.Max(0, (int)Math.Round(pane.VerticalSplit?.Value ?? 0));
        int frozenColumns = Math.Max(0, (int)Math.Round(pane.HorizontalSplit?.Value ?? 0));
        return frozenRows == 0 && frozenColumns == 0
            ? null
            : new WorkbookFreezePane(frozenRows, frozenColumns, pane.TopLeftCell?.Value);
    }

    private static WorkbookFreezePane? ReadFreezePane(Worksheet worksheet)
    {
        Pane? pane = worksheet.SheetViews?
            .Elements<SheetView>()
            .Select(view => view.Pane)
            .FirstOrDefault(candidate => candidate != null);
        if (pane == null ||
            (pane.State?.Value != PaneStateValues.Frozen &&
             pane.State?.Value != PaneStateValues.FrozenSplit))
        {
            return null;
        }

        int frozenRows = Math.Max(0, (int)Math.Round(pane.VerticalSplit?.Value ?? 0));
        int frozenColumns = Math.Max(0, (int)Math.Round(pane.HorizontalSplit?.Value ?? 0));
        return frozenRows == 0 && frozenColumns == 0
            ? null
            : new WorkbookFreezePane(frozenRows, frozenColumns, pane.TopLeftCell?.Value);
    }

    public void SaveTable(string filePath, string sheetName, WorkbookTableData table)
        => SaveTables(filePath, [table with { Name = sheetName }]);

    public void SaveTables(string filePath, IReadOnlyList<WorkbookTableData> tables)
    {
        if (tables.Count == 0)
            return;

        using SpreadsheetDocument document = SpreadsheetDocument.Open(filePath, true);
        WorkbookPart workbookPart = GetWorkbookPart(document);
        IReadOnlyList<string>? sharedStrings = BuildSharedStringCache(workbookPart);

        foreach (WorkbookTableData table in tables)
            SaveTable(workbookPart, table.Name, table, sharedStrings);

        CalculationProperties calculation = GetWorkbook(workbookPart).CalculationProperties
            ?? GetWorkbook(workbookPart).AppendChild(new CalculationProperties());
        calculation.ForceFullCalculation = true;
        calculation.FullCalculationOnLoad = true;
        calculation.CalculationId = 0;

        GetWorkbook(workbookPart).Save();
    }

    public void ApplyCellEdits(string filePath, IReadOnlyList<WorkbookCellEdit> edits)
        => ApplyChanges(filePath, edits, [], []);

    public void ApplyChanges(
        string filePath,
        IReadOnlyList<WorkbookCellEdit> cellEdits,
        IReadOnlyList<WorkbookCellFormatEdit> formatEdits,
        IReadOnlyList<WorkbookSheetLayoutEdit> layoutEdits)
    {
        if (cellEdits.Count == 0 && formatEdits.Count == 0 && layoutEdits.Count == 0)
            return;

        using SpreadsheetDocument document = SpreadsheetDocument.Open(filePath, true);
        WorkbookPart workbookPart = GetWorkbookPart(document);
        if (cellEdits.Count > 0 && formatEdits.Count == 0 && layoutEdits.Count == 0)
            ApplyCellEditsStreaming(workbookPart, cellEdits);
        else
            ApplyCellEdits(workbookPart, cellEdits);
        ApplyCellFormats(workbookPart, formatEdits);
        ApplySheetLayouts(workbookPart, layoutEdits);

        if (cellEdits.Count > 0)
            MarkWorkbookForRecalculation(workbookPart);
        GetWorkbook(workbookPart).Save();
    }

    private static void ApplyCellEditsStreaming(
        WorkbookPart workbookPart,
        IReadOnlyList<WorkbookCellEdit> edits)
    {
        foreach (IGrouping<string, WorkbookCellEdit> sheetEdits in edits.GroupBy(
                     edit => edit.SheetName,
                     StringComparer.OrdinalIgnoreCase))
        {
            Sheet sheet = ResolveSheet(workbookPart, sheetEdits.Key);
            WorksheetPart worksheetPart = (WorksheetPart)workbookPart.GetPartById(sheet.Id!);
            var pendingRows = new SortedDictionary<int, List<(int Column, WorkbookCellEdit Edit)>>();
            foreach (WorkbookCellEdit edit in sheetEdits)
            {
                (int rowIndex, int columnIndex, _) = ParseCellReference(edit.CellReference);
                if (!pendingRows.TryGetValue(rowIndex, out List<(int Column, WorkbookCellEdit Edit)>? rowEdits))
                {
                    rowEdits = [];
                    pendingRows[rowIndex] = rowEdits;
                }

                rowEdits.Add((columnIndex, edit));
            }

            using var transformed = new MemoryStream();
            using (OpenXmlReader reader = OpenXmlReader.Create(worksheetPart))
            using (OpenXmlWriter writer = OpenXmlWriter.Create(transformed))
            {
                writer.WriteStartDocument();
                while (reader.Read())
                {
                    if (reader.IsStartElement && reader.ElementType == typeof(Row))
                    {
                        Row row = reader.LoadCurrentElement() as Row
                            ?? throw new InvalidDataException("Invalid worksheet row element.");
                        int rowIndex = Math.Max(0, (int)(row.RowIndex?.Value ?? 1U) - 1);
                        WritePendingRowsBefore(writer, pendingRows, rowIndex);
                        if (pendingRows.Remove(rowIndex, out List<(int Column, WorkbookCellEdit Edit)>? rowEdits))
                            ApplyEditsToRow(row, rowIndex, rowEdits);
                        writer.WriteElement(row);
                        continue;
                    }

                    if (reader.IsEndElement && reader.ElementType == typeof(SheetData))
                    {
                        WritePendingRowsBefore(writer, pendingRows, int.MaxValue);
                        writer.WriteEndElement();
                        continue;
                    }

                    if (reader.IsStartElement)
                    {
                        writer.WriteStartElement(reader);
                        string text = reader.GetText();
                        if (text.Length > 0)
                            writer.WriteString(text);
                    }
                    else if (reader.IsEndElement)
                    {
                        writer.WriteEndElement();
                    }
                }
            }

            transformed.Position = 0;
            using Stream destination = worksheetPart.GetStream(FileMode.Create, FileAccess.Write);
            transformed.CopyTo(destination);
        }
    }

    private static void WritePendingRowsBefore(
        OpenXmlWriter writer,
        SortedDictionary<int, List<(int Column, WorkbookCellEdit Edit)>> pendingRows,
        int exclusiveRowIndex)
    {
        int[] rowIndexes = pendingRows.Keys
            .TakeWhile(rowIndex => rowIndex < exclusiveRowIndex)
            .ToArray();
        foreach (int rowIndex in rowIndexes)
        {
            var row = new Row { RowIndex = (uint)rowIndex + 1 };
            ApplyEditsToRow(row, rowIndex, pendingRows[rowIndex]);
            writer.WriteElement(row);
            pendingRows.Remove(rowIndex);
        }
    }

    private static void ApplyEditsToRow(
        Row row,
        int rowIndex,
        IReadOnlyList<(int Column, WorkbookCellEdit Edit)> edits)
    {
        foreach ((int columnIndex, WorkbookCellEdit edit) in edits.OrderBy(item => item.Column))
        {
            Cell cell = GetOrCreateCell(row, rowIndex, columnIndex);
            cell.CellReference = ParseCellReference(edit.CellReference).Reference;
            SetCellInput(cell, edit.Input, edit.CachedValue);
        }
    }

    private static void ApplyCellEdits(
        WorkbookPart workbookPart,
        IReadOnlyList<WorkbookCellEdit> edits)
    {
        foreach (IGrouping<string, WorkbookCellEdit> sheetEdits in edits.GroupBy(
                     edit => edit.SheetName,
                     StringComparer.OrdinalIgnoreCase))
        {
            Sheet sheet = ResolveSheet(workbookPart, sheetEdits.Key);
            WorksheetPart worksheetPart = (WorksheetPart)workbookPart.GetPartById(sheet.Id!);
            Worksheet worksheet = worksheetPart.Worksheet ?? throw new InvalidDataException("Worksheet is missing.");
            SheetData sheetData = worksheet.GetFirstChild<SheetData>() ?? worksheet.AppendChild(new SheetData());

            foreach (WorkbookCellEdit edit in sheetEdits)
            {
                (int rowIndex, int columnIndex, string reference) = ParseCellReference(edit.CellReference);
                Row row = GetOrCreateRow(sheetData, rowIndex);
                Cell cell = GetOrCreateCell(row, rowIndex, columnIndex);
                cell.CellReference = reference;
                SetCellInput(cell, edit.Input, edit.CachedValue);
            }

            worksheet.Save();
        }
    }

    public void ApplyCellFormats(string filePath, IReadOnlyList<WorkbookCellFormatEdit> edits)
        => ApplyChanges(filePath, [], edits, []);

    private static void ApplyCellFormats(
        WorkbookPart workbookPart,
        IReadOnlyList<WorkbookCellFormatEdit> edits)
    {
        if (edits.Count == 0)
            return;

        WorkbookStylesPart stylesPart = workbookPart.WorkbookStylesPart
            ?? workbookPart.AddNewPart<WorkbookStylesPart>();
        Stylesheet styles = stylesPart.Stylesheet ??= CreateDefaultStylesheet();
        Fonts fonts = styles.Fonts ??= new Fonts(new Font());
        Fills fills = styles.Fills ??= new Fills(
            new Fill(new PatternFill { PatternType = PatternValues.None }),
            new Fill(new PatternFill { PatternType = PatternValues.Gray125 }));
        CellFormats cellFormats = styles.CellFormats ??= new CellFormats(new CellFormat());

        foreach (WorkbookCellFormatEdit edit in edits)
        {
            Sheet sheet = ResolveSheet(workbookPart, edit.SheetName);
            WorksheetPart worksheetPart = (WorksheetPart)workbookPart.GetPartById(sheet.Id!);
            Worksheet worksheet = worksheetPart.Worksheet ?? throw new InvalidDataException("Worksheet is missing.");
            SheetData sheetData = worksheet.GetFirstChild<SheetData>() ?? worksheet.AppendChild(new SheetData());
            (int rowIndex, int columnIndex, _) = ParseCellReference(edit.CellReference);
            Cell cell = GetOrCreateCell(GetOrCreateRow(sheetData, rowIndex), rowIndex, columnIndex);
            CellFormat sourceFormat = cellFormats.Elements<CellFormat>()
                .ElementAtOrDefault((int)(cell.StyleIndex?.Value ?? 0)) ?? new CellFormat();
            var targetFormat = new CellFormat(sourceFormat.OuterXml);

            bool changesFont = !string.IsNullOrWhiteSpace(edit.FontName) ||
                               edit.FontSize.HasValue ||
                               !string.IsNullOrWhiteSpace(edit.FontColor) ||
                               edit.Bold.HasValue ||
                               edit.Italic.HasValue ||
                               edit.Underline.HasValue ||
                               edit.Strike.HasValue ||
                               edit.ToggleBold ||
                               edit.ToggleItalic ||
                               edit.ToggleUnderline ||
                               edit.ToggleStrike;
            if (changesFont)
            {
                Font sourceFont = fonts.Elements<Font>()
                    .ElementAtOrDefault((int)(sourceFormat.FontId?.Value ?? 0)) ?? new Font();
                var targetFont = new Font(sourceFont.OuterXml);
                if (!string.IsNullOrWhiteSpace(edit.FontName))
                    targetFont.FontName = new FontName { Val = edit.FontName };
                if (edit.FontSize.HasValue)
                    targetFont.FontSize = new FontSize { Val = edit.FontSize.Value };
                if (!string.IsNullOrWhiteSpace(edit.FontColor))
                    targetFont.Color = new Color { Rgb = NormalizeArgb(edit.FontColor) };
                if (edit.Bold.HasValue)
                    targetFont.Bold = edit.Bold.Value ? new Bold() : null;
                else if (edit.ToggleBold)
                    targetFont.Bold = targetFont.Bold == null ? new Bold() : null;
                if (edit.Italic.HasValue)
                    targetFont.Italic = edit.Italic.Value ? new Italic() : null;
                else if (edit.ToggleItalic)
                    targetFont.Italic = targetFont.Italic == null ? new Italic() : null;
                if (edit.Underline.HasValue)
                    targetFont.Underline = edit.Underline.Value ? new Underline() : null;
                else if (edit.ToggleUnderline)
                    targetFont.Underline = targetFont.Underline == null ? new Underline() : null;
                if (edit.Strike.HasValue)
                    targetFont.Strike = edit.Strike.Value ? new Strike() : null;
                else if (edit.ToggleStrike)
                    targetFont.Strike = targetFont.Strike == null ? new Strike() : null;

                fonts.Append(targetFont);
                fonts.Count = (uint)fonts.ChildElements.Count;
                targetFormat.FontId = fonts.Count.Value - 1;
                targetFormat.ApplyFont = true;
            }

            if (!string.IsNullOrWhiteSpace(edit.FillColor))
            {
                var targetFill = new Fill(new PatternFill(
                    new ForegroundColor { Rgb = NormalizeArgb(edit.FillColor) },
                    new BackgroundColor { Indexed = 64U })
                {
                    PatternType = PatternValues.Solid
                });
                fills.Append(targetFill);
                fills.Count = (uint)fills.ChildElements.Count;
                targetFormat.FillId = fills.Count.Value - 1;
                targetFormat.ApplyFill = true;
            }

            if (!string.IsNullOrWhiteSpace(edit.NumberFormat))
            {
                targetFormat.NumberFormatId = ResolveNumberFormatId(styles, edit.NumberFormat);
                targetFormat.ApplyNumberFormat = true;
            }

            if (!string.IsNullOrWhiteSpace(edit.HorizontalAlignment) ||
                !string.IsNullOrWhiteSpace(edit.VerticalAlignment) ||
                edit.ToggleWrapText || edit.WrapText.HasValue)
            {
                Alignment alignment = targetFormat.Alignment == null
                    ? new Alignment()
                    : (Alignment)targetFormat.Alignment.CloneNode(true);
                if (!string.IsNullOrWhiteSpace(edit.HorizontalAlignment))
                {
                    alignment.Horizontal = edit.HorizontalAlignment.Trim().ToLowerInvariant() switch
                    {
                        "left" => HorizontalAlignmentValues.Left,
                        "center" => HorizontalAlignmentValues.Center,
                        "right" => HorizontalAlignmentValues.Right,
                        _ => HorizontalAlignmentValues.General
                    };
                }
                if (!string.IsNullOrWhiteSpace(edit.VerticalAlignment))
                {
                    alignment.Vertical = edit.VerticalAlignment.Trim().ToLowerInvariant() switch
                    {
                        "top" => VerticalAlignmentValues.Top,
                        "bottom" => VerticalAlignmentValues.Bottom,
                        _ => VerticalAlignmentValues.Center
                    };
                }
                if (edit.WrapText.HasValue)
                    alignment.WrapText = edit.WrapText.Value;
                else if (edit.ToggleWrapText)
                    alignment.WrapText = !(alignment.WrapText?.Value ?? false);
                targetFormat.Alignment = alignment;
                targetFormat.ApplyAlignment = true;
            }

            cellFormats.Append(targetFormat);
            cellFormats.Count = (uint)cellFormats.ChildElements.Count;
            cell.StyleIndex = cellFormats.Count.Value - 1;
            worksheet.Save();
        }

        styles.Save();
    }

    private static uint ResolveNumberFormatId(Stylesheet styles, string formatCode)
    {
        string normalized = formatCode.Trim();
        uint? builtIn = normalized.ToUpperInvariant() switch
        {
            "GENERAL" => 0,
            "0" => 1,
            "0.00" => 2,
            "#,##0" => 3,
            "#,##0.00" => 4,
            "0%" => 9,
            "0.00%" => 10,
            "MM-DD-YY" => 14,
            "@" => 49,
            _ => null
        };
        if (builtIn.HasValue)
            return builtIn.Value;

        NumberingFormats numberingFormats = styles.NumberingFormats ??= new NumberingFormats();
        NumberingFormat? existing = numberingFormats.Elements<NumberingFormat>()
            .FirstOrDefault(item => string.Equals(
                item.FormatCode?.Value,
                normalized,
                StringComparison.OrdinalIgnoreCase));
        if (existing?.NumberFormatId?.Value is uint existingId)
            return existingId;

        uint nextId = Math.Max(
            164U,
            numberingFormats.Elements<NumberingFormat>()
                .Select(item => item.NumberFormatId?.Value ?? 163U)
                .DefaultIfEmpty(163U)
                .Max() + 1);
        numberingFormats.Append(new NumberingFormat
        {
            NumberFormatId = nextId,
            FormatCode = normalized
        });
        numberingFormats.Count = (uint)numberingFormats.ChildElements.Count;
        return nextId;
    }

    public void ApplySheetLayouts(string filePath, IReadOnlyList<WorkbookSheetLayoutEdit> edits)
        => ApplyChanges(filePath, [], [], edits);

    private static void ApplySheetLayouts(
        WorkbookPart workbookPart,
        IReadOnlyList<WorkbookSheetLayoutEdit> edits)
    {
        if (edits.Count == 0)
            return;

        foreach (WorkbookSheetLayoutEdit edit in edits)
        {
            Sheet sheet = ResolveSheet(workbookPart, edit.SheetName);
            WorksheetPart worksheetPart = (WorksheetPart)workbookPart.GetPartById(sheet.Id!);
            Worksheet worksheet = worksheetPart.Worksheet ?? throw new InvalidDataException("Worksheet is missing.");
            SheetData sheetData = worksheet.GetFirstChild<SheetData>() ?? worksheet.AppendChild(new SheetData());

            ApplyColumnWidths(worksheet, edit.ColumnWidths);
            for (int rowIndex = 0; rowIndex < edit.RowHeights.Count; rowIndex++)
            {
                double? requestedHeight = edit.RowHeights[rowIndex];
                if (requestedHeight is not > 0)
                    continue;

                Row row = GetOrCreateRow(sheetData, rowIndex);
                row.Height = PixelsToPoints(requestedHeight.Value);
                row.CustomHeight = true;
            }

            if (edit.UpdateFreezePane)
                ApplyFreezePane(worksheet, edit.FreezePane);

            worksheet.Save();
        }
    }

    private static void MarkWorkbookForRecalculation(WorkbookPart workbookPart)
    {
        CalculationProperties calculation = GetWorkbook(workbookPart).CalculationProperties
            ?? GetWorkbook(workbookPart).AppendChild(new CalculationProperties());
        calculation.ForceFullCalculation = true;
        calculation.FullCalculationOnLoad = true;
        calculation.CalculationId = 0;
    }

    private static void ApplyFreezePane(Worksheet worksheet, WorkbookFreezePane? freezePane)
    {
        SheetViews? sheetViews = worksheet.GetFirstChild<SheetViews>();
        if (sheetViews == null)
        {
            OpenXmlElement? insertBefore = worksheet.GetFirstChild<SheetFormatProperties>();
            insertBefore ??= worksheet.GetFirstChild<Columns>();
            insertBefore ??= worksheet.GetFirstChild<SheetData>();
            sheetViews = insertBefore == null
                ? worksheet.AppendChild(new SheetViews())
                : worksheet.InsertBefore(new SheetViews(), insertBefore);
        }
        SheetView sheetView = sheetViews.Elements<SheetView>().FirstOrDefault()
            ?? sheetViews.AppendChild(new SheetView { WorkbookViewId = 0U });

        if (freezePane is not { IsFrozen: true })
        {
            sheetView.Pane = null;
            foreach (Selection selection in sheetView.Elements<Selection>())
                selection.Pane = null;
            return;
        }

        int frozenRows = Math.Max(0, freezePane.FrozenRows);
        int frozenColumns = Math.Max(0, freezePane.FrozenColumns);
        PaneValues activePane = frozenRows > 0 && frozenColumns > 0
            ? PaneValues.BottomRight
            : frozenRows > 0
                ? PaneValues.BottomLeft
                : PaneValues.TopRight;
        string topLeftCell = string.IsNullOrWhiteSpace(freezePane.TopLeftCell)
            ? $"{ColumnName(frozenColumns)}{frozenRows + 1}"
            : freezePane.TopLeftCell;

        sheetView.Pane = new Pane
        {
            State = PaneStateValues.Frozen,
            HorizontalSplit = frozenColumns > 0 ? frozenColumns : null,
            VerticalSplit = frozenRows > 0 ? frozenRows : null,
            TopLeftCell = topLeftCell,
            ActivePane = activePane
        };
    }

    private static Stylesheet CreateDefaultStylesheet()
        => new(
            new Fonts(new Font()),
            new Fills(
                new Fill(new PatternFill { PatternType = PatternValues.None }),
                new Fill(new PatternFill { PatternType = PatternValues.Gray125 })),
            new Borders(new Border()),
            new CellStyleFormats(new CellFormat()),
            new CellFormats(new CellFormat()));

    private static string NormalizeArgb(string value)
    {
        string hex = (value ?? string.Empty).Trim().TrimStart('#').ToUpperInvariant();
        return hex.Length switch
        {
            6 => $"FF{hex}",
            8 => hex,
            _ => "FF000000"
        };
    }

    private static void SaveTable(
        WorkbookPart workbookPart,
        string sheetName,
        WorkbookTableData table,
        IReadOnlyList<string>? sharedStrings)
    {
        Sheet sheet = ResolveSheet(workbookPart, sheetName);
        WorksheetPart worksheetPart = (WorksheetPart)workbookPart.GetPartById(sheet.Id!);
        Worksheet worksheet = worksheetPart.Worksheet ?? throw new InvalidDataException("Worksheet is missing.");
        SheetData sheetData = worksheet.GetFirstChild<SheetData>()
            ?? worksheet.AppendChild(new SheetData());

        IReadOnlyList<IReadOnlyList<string>> allRows = new[] { table.Headers }.Concat(table.Rows).ToList();

        for (int rowIndex = 0; rowIndex < allRows.Count; rowIndex++)
        {
            IReadOnlyList<string> values = allRows[rowIndex];
            IReadOnlyList<string?> formulas = table.Formulas != null && rowIndex < table.Formulas.Count
                ? table.Formulas[rowIndex]
                : [];
            IReadOnlyList<WorkbookCellFormat?> formats = table.CellFormats != null && rowIndex < table.CellFormats.Count
                ? table.CellFormats[rowIndex]
                : [];
            int columnCount = Math.Max(Math.Max(values.Count, formulas.Count), formats.Count);
            double? requestedHeight = table.RowHeights != null && rowIndex < table.RowHeights.Count
                ? table.RowHeights[rowIndex]
                : null;
            bool hasCustomHeight = requestedHeight is > 0;
            Row? row = sheetData.Elements<Row>()
                .FirstOrDefault(item => item.RowIndex?.Value == (uint)rowIndex + 1);
            if (row == null && columnCount == 0 && !hasCustomHeight)
                continue;

            row ??= GetOrCreateRow(sheetData, rowIndex);

            if (hasCustomHeight)
            {
                row.Height = PixelsToPoints(requestedHeight!.Value);
                row.CustomHeight = true;
            }

            for (int columnIndex = 0; columnIndex < columnCount; columnIndex++)
            {
                string value = columnIndex < values.Count ? values[columnIndex] : string.Empty;
                string? formula = columnIndex < formulas.Count ? formulas[columnIndex] : null;
                WorkbookCellFormat? format = columnIndex < formats.Count ? formats[columnIndex] : null;
                string cellReference = $"{ColumnName(columnIndex)}{rowIndex + 1}";
                Cell? cell = row.Elements<Cell>().FirstOrDefault(item =>
                    string.Equals(item.CellReference?.Value, cellReference, StringComparison.OrdinalIgnoreCase));
                if (cell == null && string.IsNullOrEmpty(value) && string.IsNullOrWhiteSpace(formula) && format == null)
                    continue;

                cell ??= GetOrCreateCell(row, rowIndex, columnIndex);
                if (format != null)
                    cell.StyleIndex = format.StyleIndex;
                string? existingFormula = NormalizeFormula(cell.CellFormula?.Text);
                string existingValue = GetCellText(cell, sharedStrings);

                if (string.Equals(existingValue, value, StringComparison.Ordinal) &&
                    ((string.IsNullOrWhiteSpace(formula) && cell.CellFormula == null) ||
                     (!string.IsNullOrWhiteSpace(formula) &&
                      string.Equals(existingFormula, NormalizeFormula(formula), StringComparison.Ordinal))))
                {
                    continue;
                }

                if (!string.IsNullOrWhiteSpace(formula))
                {
                    SetCellFormula(cell, formula, value);
                }
                else if (cell.CellFormula != null &&
                         string.Equals(existingValue, value, StringComparison.Ordinal))
                {
                    // Preserve shared/array formulas that the web engine did not rewrite.
                    continue;
                }
                else
                {
                    SetCellText(cell, value);
                }
            }
        }

        ApplyColumnWidths(worksheet, table.ColumnWidths);

        worksheet.Save();
    }

    private static WorkbookPart GetWorkbookPart(SpreadsheetDocument document)
        => document.WorkbookPart ?? throw new InvalidDataException("Workbook part is missing.");

    private static Workbook GetWorkbook(WorkbookPart workbookPart)
        => workbookPart.Workbook ?? throw new InvalidDataException("Workbook is missing.");

    private static Sheet ResolveSheet(WorkbookPart workbookPart, string? sheetName)
    {
        Workbook workbook = GetWorkbook(workbookPart);
        IEnumerable<Sheet> sheets = workbook.Sheets?.Elements<Sheet>()
            ?? throw new InvalidDataException("Workbook has no sheets.");

        Sheet? sheet = string.IsNullOrWhiteSpace(sheetName)
            ? sheets.FirstOrDefault()
            : sheets.FirstOrDefault(x => string.Equals(x.Name?.Value, sheetName, StringComparison.OrdinalIgnoreCase));

        return sheet ?? throw new InvalidDataException($"Sheet '{sheetName ?? "(first)"}' was not found.");
    }

    private static (
        List<IReadOnlyList<string>> Values,
        List<IReadOnlyList<string?>> Formulas,
        List<IReadOnlyList<WorkbookCellFormat?>> CellFormats,
        List<double?> RowHeights) ReadRows(
        WorkbookPart workbookPart,
        WorksheetPart worksheetPart,
        IReadOnlyList<string>? sharedStrings)
    {
        Worksheet worksheet = worksheetPart.Worksheet ?? throw new InvalidDataException("Worksheet is missing.");
        SheetData sheetData = worksheet.GetFirstChild<SheetData>()
            ?? throw new InvalidDataException("Worksheet has no sheet data.");

        var rows = new List<IReadOnlyList<string>>();
        var formulas = new List<IReadOnlyList<string?>>();
        var cellFormats = new List<IReadOnlyList<WorkbookCellFormat?>>();
        var rowHeights = new List<double?>();
        foreach (Row row in sheetData.Elements<Row>())
        {
            int rowIndex = Math.Max(0, (int)(row.RowIndex?.Value ?? (uint)(rows.Count + 1)) - 1);
            while (rows.Count < rowIndex)
            {
                rows.Add([]);
                formulas.Add([]);
                cellFormats.Add([]);
                rowHeights.Add(null);
            }

            var values = new List<string>();
            var rowFormulas = new List<string?>();
            var rowFormats = new List<WorkbookCellFormat?>();
            foreach (Cell cell in row.Elements<Cell>())
            {
                int columnIndex = GetColumnIndex(cell.CellReference?.Value);
                while (values.Count < columnIndex)
                {
                    values.Add(string.Empty);
                    rowFormulas.Add(null);
                    rowFormats.Add(null);
                }

                values.Add(GetCellText(cell, sharedStrings));
                rowFormulas.Add(NormalizeFormula(cell.CellFormula?.Text));
                rowFormats.Add(ReadCellFormat(workbookPart, cell.StyleIndex?.Value ?? 0));
            }

            rows.Add(values);
            formulas.Add(rowFormulas);
            cellFormats.Add(rowFormats);
            rowHeights.Add(row.Height?.Value is > 0 ? PointsToPixels(row.Height.Value) : null);
        }

        return (rows, formulas, cellFormats, rowHeights);
    }

    private static WorkbookCellFormat ReadCellFormat(WorkbookPart workbookPart, uint styleIndex)
    {
        Stylesheet? stylesheet = workbookPart.WorkbookStylesPart?.Stylesheet;
        DocumentFormat.OpenXml.Spreadsheet.CellFormat? cellFormat = stylesheet?.CellFormats?
            .Elements<DocumentFormat.OpenXml.Spreadsheet.CellFormat>()
            .ElementAtOrDefault((int)styleIndex);
        if (cellFormat == null)
            return new WorkbookCellFormat(styleIndex);

        Font? font = stylesheet?.Fonts?.Elements<Font>()
            .ElementAtOrDefault((int)(cellFormat.FontId?.Value ?? 0));
        Fill? fill = stylesheet?.Fills?.Elements<Fill>()
            .ElementAtOrDefault((int)(cellFormat.FillId?.Value ?? 0));
        Alignment? alignment = cellFormat.Alignment;
        uint numberFormatId = cellFormat.NumberFormatId?.Value ?? 0;

        return new WorkbookCellFormat(
            styleIndex,
            font?.FontName?.Val?.Value,
            font?.FontSize?.Val?.Value,
            ReadColor(font?.Color),
            font?.Bold != null,
            font?.Italic != null,
            font?.Underline != null,
            font?.Strike != null,
            ReadColor(fill?.PatternFill?.ForegroundColor),
            ReadNumberFormat(stylesheet, numberFormatId),
            alignment?.Horizontal?.InnerText?.ToLowerInvariant(),
            alignment?.Vertical?.InnerText?.ToLowerInvariant(),
            alignment?.WrapText?.Value ?? false);
    }

    private static string? ReadColor(ColorType? color)
    {
        if (color == null)
            return null;

        string rgb = color.Rgb?.Value ?? string.Empty;
        if (rgb.Length >= 6)
            return $"#{rgb.Substring(rgb.Length - 6).ToUpperInvariant()}";

        if (color.Indexed?.Value is uint indexed)
        {
            return indexed switch
            {
                0 => "#000000",
                1 => "#FFFFFF",
                2 => "#FF0000",
                3 => "#00FF00",
                4 => "#0000FF",
                5 => "#FFFF00",
                6 => "#FF00FF",
                7 => "#00FFFF",
                _ => null
            };
        }

        return color.Theme?.Value is uint theme
            ? theme switch
            {
                0 => "#FFFFFF",
                1 => "#000000",
                2 => "#E7E6E6",
                3 => "#44546A",
                4 => "#4472C4",
                5 => "#ED7D31",
                6 => "#A5A5A5",
                7 => "#FFC000",
                8 => "#5B9BD5",
                9 => "#70AD47",
                10 => "#0563C1",
                11 => "#954F72",
                _ => null
            }
            : null;
    }

    private static string ReadNumberFormat(Stylesheet? stylesheet, uint numberFormatId)
    {
        string? custom = stylesheet?.NumberingFormats?.Elements<NumberingFormat>()
            .FirstOrDefault(item => item.NumberFormatId?.Value == numberFormatId)
            ?.FormatCode?.Value;
        if (!string.IsNullOrWhiteSpace(custom))
            return custom;

        return numberFormatId switch
        {
            1 => "0",
            2 => "0.00",
            3 => "#,##0",
            4 => "#,##0.00",
            9 => "0%",
            10 => "0.00%",
            14 => "mm-dd-yy",
            49 => "@",
            _ => "General"
        };
    }

    private static IReadOnlyList<double?> ReadColumnWidths(Worksheet? worksheet, int columnCount)
        => ReadColumnWidths(worksheet?.GetFirstChild<Columns>(), columnCount);

    private static IReadOnlyList<double?> ReadColumnWidths(Columns? columns, int columnCount)
    {
        if (columnCount <= 0)
            return [];

        var widths = Enumerable.Repeat<double?>(null, columnCount).ToList();
        foreach (Column column in columns?.Elements<Column>() ?? [])
        {
            if (column.Width?.Value is not > 0)
                continue;

            int first = Math.Max(0, (int)(column.Min?.Value ?? 1) - 1);
            int last = Math.Min(columnCount - 1, (int)(column.Max?.Value ?? (uint)(first + 1)) - 1);
            double pixels = ExcelWidthToPixels(column.Width.Value);
            for (int index = first; index <= last; index++)
                widths[index] = pixels;
        }

        return widths;
    }

    private sealed record MaterializedCell(
        string Value,
        string? Formula,
        WorkbookCellFormat Format);

    private static void ApplyColumnWidths(Worksheet worksheet, IReadOnlyList<double?>? widths)
    {
        if (widths == null || widths.All(width => width is not > 0))
            return;

        Columns columns = worksheet.GetFirstChild<Columns>()
            ?? worksheet.InsertBefore(new Columns(), worksheet.GetFirstChild<SheetData>());
        for (int index = 0; index < widths.Count; index++)
        {
            if (widths[index] is not > 0)
                continue;

            uint oneBasedIndex = (uint)index + 1;
            Column? column = columns.Elements<Column>().FirstOrDefault(item =>
                (item.Min?.Value ?? 0) <= oneBasedIndex && (item.Max?.Value ?? 0) >= oneBasedIndex);
            if (column == null)
            {
                column = new Column { Min = oneBasedIndex, Max = oneBasedIndex };
                columns.Append(column);
            }

            column.Width = PixelsToExcelWidth(widths[index]!.Value);
            column.CustomWidth = true;
        }
    }

    private static double ExcelWidthToPixels(double width)
        => Math.Max(1, Math.Round(width * 7 + 5, 2));

    private static double PixelsToExcelWidth(double pixels)
        => Math.Max(0.1, Math.Round((pixels - 5) / 7, 4));

    private static double PointsToPixels(double points)
        => Math.Round(points * 96d / 72d, 2);

    private static double PixelsToPoints(double pixels)
        => Math.Round(pixels * 72d / 96d, 2);

    private static string? NormalizeFormula(string? formula)
    {
        if (string.IsNullOrWhiteSpace(formula))
            return null;

        return formula.Trim().TrimStart('=');
    }

    private static IReadOnlyList<string>? BuildSharedStringCache(WorkbookPart workbookPart)
    {
        SharedStringTable? table = workbookPart.SharedStringTablePart?.SharedStringTable;
        return table?.Elements<SharedStringItem>()
            .Select(item => OpenXmlTextCodec.Decode(item.InnerText))
            .ToList();
    }

    private static string GetCellText(Cell cell, IReadOnlyList<string>? sharedStrings)
    {
        string value = cell.CellValue?.Text ?? cell.InnerText ?? string.Empty;

        if (cell.DataType?.Value == CellValues.SharedString &&
            int.TryParse(value, out int sharedIndex) &&
            sharedStrings != null)
        {
            return sharedIndex >= 0 && sharedIndex < sharedStrings.Count
                ? sharedStrings[sharedIndex]
                : string.Empty;
        }

        if (cell.DataType?.Value == CellValues.InlineString)
            return OpenXmlTextCodec.Decode(cell.InlineString?.InnerText);

        return OpenXmlTextCodec.Decode(value.Trim());
    }

    private static void SetCellText(Cell cell, string value)
    {
        cell.DataType = CellValues.InlineString;
        cell.CellFormula = null;
        cell.CellValue = null;
        cell.InlineString = new InlineString(new Text(value ?? string.Empty)
        {
            Space = SpaceProcessingModeValues.Preserve
        });
    }

    private static void SetCellFormula(Cell cell, string formula, string cachedValue)
    {
        cell.InlineString = null;
        cell.CellFormula = new CellFormula(NormalizeFormula(formula) ?? string.Empty);
        cell.CellValue = new CellValue(cachedValue ?? string.Empty);

        if (bool.TryParse(cachedValue, out bool booleanValue))
        {
            cell.DataType = CellValues.Boolean;
            cell.CellValue = new CellValue(booleanValue ? "1" : "0");
        }
        else if (double.TryParse(cachedValue, System.Globalization.NumberStyles.Any,
                     System.Globalization.CultureInfo.InvariantCulture, out _))
            cell.DataType = null;
        else
            cell.DataType = CellValues.String;
    }

    private static void SetCellInput(Cell cell, string input, string? cachedValue = null)
    {
        string value = input ?? string.Empty;
        if (value.StartsWith('=') && value.Length > 1)
        {
            SetCellFormula(cell, value, cachedValue ?? string.Empty);
            return;
        }

        if (value.StartsWith('\''))
        {
            SetCellText(cell, value[1..]);
            return;
        }

        if (bool.TryParse(value, out bool booleanValue))
        {
            cell.InlineString = null;
            cell.CellFormula = null;
            cell.DataType = CellValues.Boolean;
            cell.CellValue = new CellValue(booleanValue ? "1" : "0");
            return;
        }

        if (TryParseNumber(value, out double number))
        {
            cell.InlineString = null;
            cell.CellFormula = null;
            cell.DataType = null;
            cell.CellValue = new CellValue(number.ToString("R", CultureInfo.InvariantCulture));
            return;
        }

        SetCellText(cell, value);
    }

    private static bool TryParseNumber(string value, out double number)
    {
        NumberStyles styles = NumberStyles.Float | NumberStyles.AllowThousands;
        CultureInfo vietnamese = CultureInfo.GetCultureInfo("vi-VN");
        if (value.Contains(',') && !value.Contains('.'))
            return double.TryParse(value, styles, vietnamese, out number);

        if (value.Contains(',') && value.Contains('.'))
            return double.TryParse(value, styles, vietnamese, out number) ||
                   double.TryParse(value, styles, CultureInfo.InvariantCulture, out number);

        return double.TryParse(value, styles, CultureInfo.InvariantCulture, out number) ||
               double.TryParse(value, styles, vietnamese, out number);
    }

    private static (int RowIndex, int ColumnIndex, string Reference) ParseCellReference(string value)
    {
        Match match = Regex.Match(value ?? string.Empty, "^\\$?([A-Za-z]{1,3})\\$?(\\d+)$");
        if (!match.Success || !int.TryParse(match.Groups[2].Value, out int oneBasedRow) || oneBasedRow < 1)
            throw new InvalidDataException($"Invalid cell reference: '{value}'.");

        int columnIndex = 0;
        foreach (char character in match.Groups[1].Value.ToUpperInvariant())
            columnIndex = checked(columnIndex * 26 + character - 'A' + 1);

        columnIndex--;
        return (oneBasedRow - 1, columnIndex, $"{ColumnName(columnIndex)}{oneBasedRow}");
    }

    private static Row GetOrCreateRow(SheetData sheetData, int zeroBasedRowIndex)
    {
        uint rowIndex = (uint)zeroBasedRowIndex + 1;
        Row? row = sheetData.Elements<Row>().FirstOrDefault(item => item.RowIndex?.Value == rowIndex);
        if (row != null)
            return row;

        row = new Row { RowIndex = rowIndex };
        Row? nextRow = sheetData.Elements<Row>().FirstOrDefault(item => item.RowIndex?.Value > rowIndex);
        if (nextRow != null)
            sheetData.InsertBefore(row, nextRow);
        else
            sheetData.Append(row);

        return row;
    }

    private static Cell GetOrCreateCell(Row row, int zeroBasedRowIndex, int zeroBasedColumnIndex)
    {
        string cellReference = $"{ColumnName(zeroBasedColumnIndex)}{zeroBasedRowIndex + 1}";
        Cell? cell = row.Elements<Cell>()
            .FirstOrDefault(item => string.Equals(item.CellReference?.Value, cellReference, StringComparison.OrdinalIgnoreCase));

        if (cell != null)
            return cell;

        cell = new Cell { CellReference = cellReference };
        Cell? nextCell = row.Elements<Cell>()
            .FirstOrDefault(item => GetColumnIndex(item.CellReference?.Value) > zeroBasedColumnIndex);

        if (nextCell != null)
            row.InsertBefore(cell, nextCell);
        else
            row.Append(cell);

        return cell;
    }

    private static int GetColumnIndex(string? cellReference)
    {
        if (string.IsNullOrWhiteSpace(cellReference))
            return 0;

        int columnIndex = 0;
        foreach (char c in cellReference)
        {
            if (!char.IsLetter(c))
                break;

            columnIndex *= 26;
            columnIndex += char.ToUpperInvariant(c) - 'A' + 1;
        }

        return Math.Max(0, columnIndex - 1);
    }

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
}
