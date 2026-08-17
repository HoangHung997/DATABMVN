using System.Text;

namespace H2.Core;

public static class MergeFieldFormat
{
    public const string Upper = "UPPER";
    public const string Date = "DD/MM/YYYY";
    public const string LongVietnameseDate = "DD_MM_YYYY";
    public const string Day = "DD";
    public const string Month = "MM";
    public const string Year = "YYYY";
    public const string VietnameseThousands = "#.###VN";
    public const string EnglishThousands = "#.###EN";

    public static string Normalize(string? format)
    {
        if (string.IsNullOrWhiteSpace(format))
            return string.Empty;

        return string.Join(",", SplitItems(format).Select(NormalizeItem));
    }

    public static IReadOnlyList<string> SplitItems(string? format)
    {
        if (string.IsNullOrWhiteSpace(format))
            return [];

        string text = format!;
        var result = new List<string>();
        var current = new StringBuilder();

        for (int index = 0; index < text.Length; index++)
        {
            char character = text[index];
            if (character == ',' && !IsNumericPatternComma(current, text, index))
            {
                AddItem(result, current);
                continue;
            }

            current.Append(character);
        }

        AddItem(result, current);
        return result;
    }

    public static string NormalizeItem(string? format)
    {
        string normalized = (format ?? string.Empty).Trim().ToUpperInvariant();
        if (normalized.EndsWith("VI", StringComparison.Ordinal) && IsNumberFormat(normalized))
            normalized = normalized.Substring(0, normalized.Length - 2) + "VN";

        return normalized;
    }

    public static bool IsDateFormat(string? format)
    {
        string key = NormalizeItem(format);
        return key is Date or LongVietnameseDate or Day or Month or Year;
    }

    public static bool IsNumberFormat(string? format)
    {
        string key = (format ?? string.Empty).Trim().ToUpperInvariant();
        if (key.EndsWith("VN", StringComparison.Ordinal) ||
            key.EndsWith("VI", StringComparison.Ordinal) ||
            key.EndsWith("EN", StringComparison.Ordinal))
        {
            key = key.Substring(0, key.Length - 2);
        }

        return key.Length > 1 &&
               (key[0] == '#' || key[0] == '0') &&
               key.All(character => character is '#' or '0' or '.' or ',') &&
               (key.Contains('.') || key.Contains(','));
    }

    private static bool IsNumericPatternComma(StringBuilder current, string text, int commaIndex)
    {
        string prefix = current.ToString().Trim();
        if (prefix.Length == 0 || !prefix.All(character => character is '#' or '0' or '.' or ','))
            return false;

        int nextIndex = commaIndex + 1;
        while (nextIndex < text.Length && char.IsWhiteSpace(text[nextIndex]))
            nextIndex++;

        return nextIndex < text.Length && (text[nextIndex] == '#' || text[nextIndex] == '0');
    }

    private static void AddItem(List<string> result, StringBuilder current)
    {
        string item = current.ToString().Trim();
        current.Clear();
        if (item.Length > 0)
            result.Add(item);
    }
}
