using System.Text;
using System.Text.RegularExpressions;

namespace H2.Core;

public static class SpreadsheetClipboardCodec
{
    public static string Encode(IReadOnlyList<IReadOnlyList<string>> rows)
    {
        var result = new StringBuilder();
        for (int rowIndex = 0; rowIndex < rows.Count; rowIndex++)
        {
            if (rowIndex > 0)
                result.Append("\r\n");

            IReadOnlyList<string> row = rows[rowIndex];
            for (int columnIndex = 0; columnIndex < row.Count; columnIndex++)
            {
                if (columnIndex > 0)
                    result.Append('\t');
                AppendField(result, row[columnIndex] ?? string.Empty);
            }
        }

        return result.ToString();
    }

    public static IReadOnlyList<IReadOnlyList<string>> Decode(string? text)
    {
        string input = text ?? string.Empty;
        var rows = new List<IReadOnlyList<string>>();
        var row = new List<string>();
        var field = new StringBuilder();
        bool quoted = false;
        bool endedWithRowBreak = false;

        for (int index = 0; index < input.Length; index++)
        {
            char character = input[index];
            if (quoted)
            {
                if (character == '"' && index + 1 < input.Length && input[index + 1] == '"')
                {
                    field.Append('"');
                    index++;
                }
                else if (character == '"')
                {
                    quoted = false;
                }
                else
                {
                    field.Append(character);
                }
                continue;
            }

            if (character == '"' && field.Length == 0)
            {
                quoted = true;
                endedWithRowBreak = false;
            }
            else if (character == '\t')
            {
                row.Add(field.ToString());
                field.Clear();
                endedWithRowBreak = false;
            }
            else if (character is '\r' or '\n')
            {
                if (character == '\r' && index + 1 < input.Length && input[index + 1] == '\n')
                    index++;
                row.Add(field.ToString());
                field.Clear();
                rows.Add(row);
                row = new List<string>();
                endedWithRowBreak = true;
            }
            else
            {
                field.Append(character);
                endedWithRowBreak = false;
            }
        }

        if (!endedWithRowBreak || rows.Count == 0)
        {
            row.Add(field.ToString());
            rows.Add(row);
        }

        return rows;
    }

    private static void AppendField(StringBuilder target, string value)
    {
        bool quote = value.IndexOfAny(new[] { '\t', '\r', '\n', '"' }) >= 0;
        if (!quote)
        {
            target.Append(value);
            return;
        }

        target.Append('"');
        target.Append(value.Replace("\"", "\"\""));
        target.Append('"');
    }
}

public static class SpreadsheetFormulaTranslator
{
    private static readonly Regex CellReference = new(
        @"(?<![A-Z0-9_.])(?<prefix>(?:(?:'[^']+'|[A-Z_][A-Z0-9_.]*)!)?)(?<columnAbsolute>\$?)(?<column>[A-Z]{1,3})(?<rowAbsolute>\$?)(?<row>\d+)",
        RegexOptions.IgnoreCase | RegexOptions.CultureInvariant | RegexOptions.Compiled);

    public static string Translate(string? input, int rowOffset, int columnOffset)
    {
        string formula = input ?? string.Empty;
        if (!formula.StartsWith("=", StringComparison.Ordinal) ||
            (rowOffset == 0 && columnOffset == 0))
        {
            return formula;
        }

        var result = new StringBuilder(formula.Length + 8);
        int segmentStart = 0;
        bool inString = false;
        for (int index = 0; index < formula.Length; index++)
        {
            if (formula[index] != '"')
                continue;

            if (inString && index + 1 < formula.Length && formula[index + 1] == '"')
            {
                index++;
                continue;
            }

            if (!inString)
            {
                result.Append(TranslateSegment(formula.Substring(segmentStart, index - segmentStart), rowOffset, columnOffset));
                segmentStart = index;
                inString = true;
            }
            else
            {
                result.Append(formula.Substring(segmentStart, index - segmentStart + 1));
                segmentStart = index + 1;
                inString = false;
            }
        }

        string tail = formula.Substring(segmentStart);
        result.Append(inString ? tail : TranslateSegment(tail, rowOffset, columnOffset));
        return result.ToString();
    }

    private static string TranslateSegment(string segment, int rowOffset, int columnOffset)
        => CellReference.Replace(segment, match =>
        {
            int column = ParseColumn(match.Groups["column"].Value);
            int row = int.Parse(match.Groups["row"].Value) - 1;
            if (!match.Groups["columnAbsolute"].Success || match.Groups["columnAbsolute"].Value.Length == 0)
                column += columnOffset;
            if (!match.Groups["rowAbsolute"].Success || match.Groups["rowAbsolute"].Value.Length == 0)
                row += rowOffset;

            if (column < 0 || row < 0)
                return "#REF!";

            return match.Groups["prefix"].Value +
                   match.Groups["columnAbsolute"].Value +
                   SpreadsheetFormulaParser.ToColumnName(column) +
                   match.Groups["rowAbsolute"].Value +
                   (row + 1);
        });

    private static int ParseColumn(string value)
    {
        int column = 0;
        foreach (char character in value.ToUpperInvariant())
            column = checked(column * 26 + character - 'A' + 1);
        return column - 1;
    }
}
