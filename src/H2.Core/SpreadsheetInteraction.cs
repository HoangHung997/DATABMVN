using System.Text.RegularExpressions;

namespace H2.Core;

public enum SpreadsheetEditMode
{
    None,
    Replace,
    EditValue,
    EditFormula
}

public readonly record struct SpreadsheetCellPosition(int Row, int Column)
{
    public bool IsValid => Row >= 0 && Column >= 0;
}

public readonly record struct SpreadsheetFormulaReference(
    string? SheetName,
    SpreadsheetCellPosition Start,
    SpreadsheetCellPosition End,
    string Token);

public sealed class SpreadsheetCommandState
{
    public SpreadsheetCellPosition SelectedCell { get; private set; } = new(0, 0);

    public SpreadsheetCellPosition EditCell { get; private set; } = new(-1, -1);

    public SpreadsheetEditMode EditMode { get; private set; }

    public string EditBuffer { get; private set; } = string.Empty;

    public string OriginalInput { get; private set; } = string.Empty;

    public bool IsEditing => EditMode != SpreadsheetEditMode.None;

    public bool IsFormulaEditing => EditMode == SpreadsheetEditMode.EditFormula;

    public void Select(SpreadsheetCellPosition position)
    {
        if (!position.IsValid)
            return;

        SelectedCell = position;
    }

    public void BeginEdit(string input, bool replace = false, string? initialText = null)
    {
        EditCell = SelectedCell;
        OriginalInput = input ?? string.Empty;
        EditBuffer = replace ? initialText ?? string.Empty : OriginalInput;
        EditMode = EditBuffer.StartsWith("=", StringComparison.Ordinal)
            ? SpreadsheetEditMode.EditFormula
            : replace
                ? SpreadsheetEditMode.Replace
                : SpreadsheetEditMode.EditValue;
    }

    public void SetEditBuffer(string input)
    {
        if (!IsEditing)
            BeginEdit(string.Empty, replace: true, initialText: input);
        else
            EditBuffer = input ?? string.Empty;

        if (EditBuffer.StartsWith("=", StringComparison.Ordinal))
            EditMode = SpreadsheetEditMode.EditFormula;
        else if (EditMode == SpreadsheetEditMode.EditFormula)
            EditMode = SpreadsheetEditMode.EditValue;
    }

    public void InsertReference(string reference, int selectionStart, int selectionLength)
    {
        if (!IsFormulaEditing || string.IsNullOrWhiteSpace(reference))
            return;

        int start = Clamp(selectionStart, 0, EditBuffer.Length);
        int length = Clamp(selectionLength, 0, EditBuffer.Length - start);
        EditBuffer = EditBuffer.Remove(start, length).Insert(start, reference);
    }

    public string Commit()
    {
        string result = EditBuffer;
        ResetEdit();
        return result;
    }

    public string Cancel()
    {
        string result = OriginalInput;
        ResetEdit();
        return result;
    }

    private void ResetEdit()
    {
        EditMode = SpreadsheetEditMode.None;
        EditCell = new SpreadsheetCellPosition(-1, -1);
        EditBuffer = string.Empty;
        OriginalInput = string.Empty;
    }

    private static int Clamp(int value, int minimum, int maximum) =>
        value < minimum ? minimum : value > maximum ? maximum : value;
}

public static class SpreadsheetFormulaParser
{
    private const string CellPattern = @"\$?([A-Z]{1,3})\$?(\d+)";
    private static readonly Regex References = new(
        @"(?<![A-Z0-9_.])(?:(?:'([^']+)'|([A-Z_][A-Z0-9_.]*))!)?(\$?[A-Z]{1,3}\$?\d+)(?::(\$?[A-Z]{1,3}\$?\d+))?",
        RegexOptions.IgnoreCase | RegexOptions.CultureInvariant | RegexOptions.Compiled);
    private static readonly Regex FunctionPrefix = new(
        @"([A-Z_][A-Z0-9_.]*)$",
        RegexOptions.IgnoreCase | RegexOptions.CultureInvariant | RegexOptions.Compiled);

    public static IReadOnlyList<SpreadsheetFormulaReference> FindReferences(string? formula)
    {
        if (formula == null || string.IsNullOrWhiteSpace(formula) ||
            !formula.StartsWith("=", StringComparison.Ordinal))
            return Array.Empty<SpreadsheetFormulaReference>();

        string formulaText = formula!;
        var references = new List<SpreadsheetFormulaReference>();
        foreach (Match match in References.Matches(formulaText))
        {
            if (!TryParseCell(match.Groups[3].Value, out SpreadsheetCellPosition start))
                continue;

            SpreadsheetCellPosition end = start;
            if (match.Groups[4].Success &&
                TryParseCell(match.Groups[4].Value, out SpreadsheetCellPosition rangeEnd))
            {
                end = rangeEnd;
            }

            string? sheet = match.Groups[1].Success
                ? match.Groups[1].Value
                : match.Groups[2].Success
                    ? match.Groups[2].Value
                    : null;
            references.Add(new SpreadsheetFormulaReference(sheet, start, end, match.Value));
        }

        return references;
    }

    public static bool TryParseCell(string? reference, out SpreadsheetCellPosition position)
    {
        position = new SpreadsheetCellPosition(-1, -1);
        Match match = Regex.Match(
            reference ?? string.Empty,
            $"^{CellPattern}$",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
        if (!match.Success || !int.TryParse(match.Groups[2].Value, out int row) || row < 1)
            return false;

        int column = 0;
        foreach (char character in match.Groups[1].Value.ToUpperInvariant())
            column = checked(column * 26 + character - 'A' + 1);

        position = new SpreadsheetCellPosition(row - 1, column - 1);
        return true;
    }

    public static string ToCellReference(SpreadsheetCellPosition position)
        => $"{ToColumnName(position.Column)}{position.Row + 1}";

    public static string ToColumnName(int zeroBasedColumn)
    {
        if (zeroBasedColumn < 0)
            return string.Empty;

        int value = zeroBasedColumn + 1;
        string column = string.Empty;
        while (value > 0)
        {
            value--;
            column = (char)('A' + value % 26) + column;
            value /= 26;
        }

        return column;
    }

    public static string GetFunctionPrefix(string? input, int caretIndex)
    {
        if (string.IsNullOrEmpty(input))
            return string.Empty;

        string inputText = input!;
        int caret = Clamp(caretIndex, 0, inputText.Length);
        Match match = FunctionPrefix.Match(inputText.Substring(0, caret));
        return match.Success ? match.Groups[1].Value : string.Empty;
    }

    private static int Clamp(int value, int minimum, int maximum) =>
        value < minimum ? minimum : value > maximum ? maximum : value;
}

public sealed record SpreadsheetFunctionInfo(string Name, string Signature, string Description)
{
    public override string ToString() => $"{Name}   {Signature}";
}

public static class SpreadsheetFunctionCatalog
{
    private static readonly SpreadsheetFunctionInfo[] Functions =
    [
        new("AVERAGE", "AVERAGE(number1, [number2], ...)", "Returns the arithmetic mean."),
        new("COUNT", "COUNT(value1, [value2], ...)", "Counts cells containing numbers."),
        new("COUNTA", "COUNTA(value1, [value2], ...)", "Counts non-empty cells."),
        new("DATE", "DATE(year, month, day)", "Creates a date value."),
        new("DAY", "DAY(serial_number)", "Returns the day of a date."),
        new("IF", "IF(logical_test, value_if_true, value_if_false)", "Returns one of two values."),
        new("IFERROR", "IFERROR(value, value_if_error)", "Handles an error result."),
        new("INDEX", "INDEX(array, row_num, [column_num])", "Returns a value at a position."),
        new("LEFT", "LEFT(text, [num_chars])", "Returns characters from the start of text."),
        new("LEN", "LEN(text)", "Returns the number of characters."),
        new("LOOKUP", "LOOKUP(lookup_value, lookup_vector, [result_vector])", "Looks up a value."),
        new("MATCH", "MATCH(lookup_value, lookup_array, [match_type])", "Returns a relative position."),
        new("MAX", "MAX(number1, [number2], ...)", "Returns the largest value."),
        new("MID", "MID(text, start_num, num_chars)", "Returns characters from the middle of text."),
        new("MIN", "MIN(number1, [number2], ...)", "Returns the smallest value."),
        new("MONTH", "MONTH(serial_number)", "Returns the month of a date."),
        new("RIGHT", "RIGHT(text, [num_chars])", "Returns characters from the end of text."),
        new("ROUND", "ROUND(number, num_digits)", "Rounds a number."),
        new("SUBTOTAL", "SUBTOTAL(function_num, ref1, [ref2], ...)", "Calculates a subtotal."),
        new("SUM", "SUM(number1, [number2], ...)", "Adds values."),
        new("SUMIF", "SUMIF(range, criteria, [sum_range])", "Adds values matching one condition."),
        new("SUMIFS", "SUMIFS(sum_range, criteria_range1, criteria1, ...)", "Adds values matching conditions."),
        new("SUMPRODUCT", "SUMPRODUCT(array1, [array2], ...)", "Returns the sum of products."),
        new("TEXT", "TEXT(value, format_text)", "Formats a value as text."),
        new("TRIM", "TRIM(text)", "Removes extra spaces."),
        new("UPPER", "UPPER(text)", "Converts text to uppercase."),
        new("VLOOKUP", "VLOOKUP(lookup_value, table_array, col_index_num, [range_lookup])", "Looks in the first table column."),
        new("XLOOKUP", "XLOOKUP(lookup_value, lookup_array, return_array, [if_not_found], ...)", "Looks up and returns a related value."),
        new("YEAR", "YEAR(serial_number)", "Returns the year of a date.")
    ];

    public static IReadOnlyList<SpreadsheetFunctionInfo> Suggest(string? prefix, int maximum = 8)
    {
        string value = (prefix ?? string.Empty).Trim();
        if (value.Length == 0)
            return Array.Empty<SpreadsheetFunctionInfo>();

        return Functions
            .Where(function => function.Name.StartsWith(value, StringComparison.OrdinalIgnoreCase))
            .Take(Math.Max(1, maximum))
            .ToArray();
    }
}
