using H2.Core;

namespace H2.Documents;

public sealed record WorkbookSheetData(
    string Name,
    IReadOnlyList<string> Headers,
    IReadOnlyList<IReadOnlyList<string>> Rows,
    FieldValueMap FieldValues);

public sealed record WorkbookTableData(
    string Name,
    IReadOnlyList<string> Headers,
    IReadOnlyList<IReadOnlyList<string>> Rows,
    IReadOnlyList<IReadOnlyList<string?>>? Formulas = null,
    IReadOnlyList<IReadOnlyList<WorkbookCellFormat?>>? CellFormats = null,
    IReadOnlyList<double?>? ColumnWidths = null,
    IReadOnlyList<double?>? RowHeights = null,
    WorkbookFreezePane? FreezePane = null);

public sealed record WorkbookFreezePane(
    int FrozenRows,
    int FrozenColumns,
    string? TopLeftCell = null)
{
    public bool IsFrozen => FrozenRows > 0 || FrozenColumns > 0;
}

public sealed record WorkbookCellFormat(
    uint StyleIndex,
    string? FontName = null,
    double? FontSize = null,
    string? FontColor = null,
    bool Bold = false,
    bool Italic = false,
    bool Underline = false,
    bool Strike = false,
    string? FillColor = null,
    string? NumberFormat = null,
    string? HorizontalAlignment = null,
    string? VerticalAlignment = null,
    bool WrapText = false);

public sealed record WorkbookCellEdit(
    string SheetName,
    string CellReference,
    string Input,
    string? CachedValue = null);

public sealed record WorkbookCellFormatEdit(
    string SheetName,
    string CellReference,
    string? FontName = null,
    double? FontSize = null,
    string? FontColor = null,
    string? FillColor = null,
    string? HorizontalAlignment = null,
    bool ToggleBold = false,
    bool ToggleItalic = false,
    bool ToggleUnderline = false,
    bool ToggleWrapText = false,
    bool? Bold = null,
    bool? Italic = null,
    bool? Underline = null,
    bool? WrapText = null,
    string? NumberFormat = null,
    string? VerticalAlignment = null,
    bool ToggleStrike = false,
    bool? Strike = null);

public sealed record WorkbookSheetLayoutEdit(
    string SheetName,
    IReadOnlyList<double?> ColumnWidths,
    IReadOnlyList<double?> RowHeights,
    WorkbookFreezePane? FreezePane = null,
    bool UpdateFreezePane = false);

public interface IWorkbookReader
{
    IReadOnlyList<string> GetSheetNames(string filePath);

    WorkbookSheetData ReadSheet(string filePath, string? sheetName = null);
}

public interface IWorkbookEditor : IWorkbookReader
{
    WorkbookTableData ReadTable(string filePath, string? sheetName = null);

    IReadOnlyList<WorkbookTableData> ReadTables(string filePath);

    void SaveTable(string filePath, string sheetName, WorkbookTableData table);

    void SaveTables(string filePath, IReadOnlyList<WorkbookTableData> tables);

    void ApplyCellEdits(string filePath, IReadOnlyList<WorkbookCellEdit> edits);

    void ApplyCellFormats(string filePath, IReadOnlyList<WorkbookCellFormatEdit> edits);

    void ApplySheetLayouts(string filePath, IReadOnlyList<WorkbookSheetLayoutEdit> edits);
}
