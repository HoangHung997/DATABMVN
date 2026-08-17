using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;

namespace H2.Documents;

public sealed class OpenXmlFormulaCacheSynchronizer
{
    public int CopyFormulaCaches(string calculatedWorkbookPath, string targetWorkbookPath)
    {
        using SpreadsheetDocument calculated = SpreadsheetDocument.Open(calculatedWorkbookPath, false);
        using SpreadsheetDocument target = SpreadsheetDocument.Open(targetWorkbookPath, true);
        WorkbookPart calculatedPart = calculated.WorkbookPart
            ?? throw new InvalidDataException("Calculated workbook part is missing.");
        WorkbookPart targetPart = target.WorkbookPart
            ?? throw new InvalidDataException("Target workbook part is missing.");

        Dictionary<string, WorksheetPart> calculatedSheets = GetSheetParts(calculatedPart);
        int updated = 0;
        foreach ((string name, WorksheetPart targetSheetPart) in GetSheetParts(targetPart))
        {
            if (!calculatedSheets.TryGetValue(name, out WorksheetPart? calculatedSheetPart))
                continue;

            Worksheet calculatedWorksheet = calculatedSheetPart.Worksheet
                ?? throw new InvalidDataException($"Calculated worksheet '{name}' is missing.");
            Worksheet targetWorksheet = targetSheetPart.Worksheet
                ?? throw new InvalidDataException($"Target worksheet '{name}' is missing.");
            Dictionary<string, Cell> calculatedCells = calculatedWorksheet
                .Descendants<Cell>()
                .Where(cell => !string.IsNullOrWhiteSpace(cell.CellReference?.Value))
                .ToDictionary(
                    cell => cell.CellReference!.Value!,
                    StringComparer.OrdinalIgnoreCase);

            foreach (Cell targetCell in targetWorksheet.Descendants<Cell>()
                         .Where(cell => cell.CellFormula != null))
            {
                string reference = targetCell.CellReference?.Value ?? string.Empty;
                if (!calculatedCells.TryGetValue(reference, out Cell? calculatedCell))
                    continue;

                targetCell.InlineString = null;
                targetCell.CellValue = calculatedCell.CellValue == null
                    ? null
                    : new CellValue(calculatedCell.CellValue.Text);
                targetCell.DataType = calculatedCell.DataType == null
                    ? null
                    : calculatedCell.DataType.Value;
                updated++;
            }

            targetWorksheet.Save();
        }

        Workbook targetWorkbook = targetPart.Workbook
            ?? throw new InvalidDataException("Target workbook is missing.");
        Workbook calculatedWorkbook = calculatedPart.Workbook
            ?? throw new InvalidDataException("Calculated workbook is missing.");
        CalculationProperties calculation = targetWorkbook.CalculationProperties
            ?? targetWorkbook.AppendChild(new CalculationProperties());
        CalculationProperties? calculatedProperties = calculatedWorkbook.CalculationProperties;
        calculation.CalculationMode = CalculateModeValues.Auto;
        calculation.ForceFullCalculation = false;
        calculation.FullCalculationOnLoad = false;
        if (calculatedProperties?.CalculationId != null)
            calculation.CalculationId = calculatedProperties.CalculationId.Value;
        targetWorkbook.Save();
        return updated;
    }

    private static Dictionary<string, WorksheetPart> GetSheetParts(WorkbookPart workbookPart)
    {
        Workbook workbook = workbookPart.Workbook
            ?? throw new InvalidDataException("Workbook is missing.");
        return (workbook.Sheets?.Elements<Sheet>() ?? [])
            .Where(sheet => sheet.Id != null && !string.IsNullOrWhiteSpace(sheet.Name?.Value))
            .ToDictionary(
                sheet => sheet.Name!.Value!,
                sheet => (WorksheetPart)workbookPart.GetPartById(sheet.Id!),
                StringComparer.OrdinalIgnoreCase);
    }
}
