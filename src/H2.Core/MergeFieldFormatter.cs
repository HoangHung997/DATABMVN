using System.Globalization;
using System.Text.RegularExpressions;

namespace H2.Core;

public static class MergeFieldFormatter
{
    private static readonly CultureInfo VietnameseCulture = new("vi-VN");
    private static readonly CultureInfo EnglishCulture = new("en-US");

    public static string FormatDefault(string? value)
    {
        string normalized = NormalizeWordText(value);
        if (string.IsNullOrEmpty(normalized))
            return string.Empty;

        return int.TryParse(normalized, out int number)
            ? number.ToString("00", CultureInfo.InvariantCulture)
            : normalized;
    }

    public static string Apply(string? value, string? format, IReadOnlyList<string>? values = null)
    {
        string result = NormalizeWordText(value);

        if (string.IsNullOrWhiteSpace(format))
            return FormatDefault(result);

        foreach (string item in MergeFieldFormat.SplitItems(MergeFieldFormat.Normalize(format)))
        {
            Match shortValueMatch = Regex.Match(item, @"^RUTGON(\d+)$", RegexOptions.CultureInvariant);
            if (shortValueMatch.Success)
            {
                int index = int.Parse(shortValueMatch.Groups[1].Value, CultureInfo.InvariantCulture);
                if (values != null && index + 1 < values.Count)
                    result = NormalizeWordText(values[index + 1]);

                continue;
            }

            if (item == MergeFieldFormat.Upper)
            {
                result = result.ToUpper(VietnameseCulture);
                continue;
            }

            if (MergeFieldFormat.IsDateFormat(item) && TryParseDate(result, out DateTime dateValue))
            {
                result = ApplyDateFormat(dateValue, item);
                continue;
            }

            if (MergeFieldFormat.IsNumberFormat(item) && TryParseNumber(result, out decimal numberValue))
            {
                result = ApplyNumberFormat(numberValue, item);
            }
        }

        return NormalizeWordText(result);
    }

    public static string NormalizeWordText(string? value)
    {
        string text = value ?? string.Empty;
        if (text.Length == 0)
            return string.Empty;

        const RegexOptions options = RegexOptions.IgnoreCase | RegexOptions.CultureInvariant;

        // Formula caches and some spreadsheet engines can surface OpenXML line-break
        // escapes as visible text. Decode them again at the final Word boundary.
        text = Regex.Replace(text, @"_x005F_x000D__x005F_x000A_", "\n", options);
        text = Regex.Replace(text, @"_x005F_x000A__x005F_x000D_", "\n", options);
        text = Regex.Replace(text, @"_x005F_x000D_(?:\r\n?|\n)", "\n", options);
        text = Regex.Replace(text, @"_x000D_(?:_x000A_|\r\n?|\n)", "\n", options);
        text = Regex.Replace(text, @"_x005F_x000[AD]_", "\n", options);
        text = Regex.Replace(text, @"_x000[AD]_", "\n", options);

        text = text.Replace("\r\n", "\n")
            .Replace('\r', '\n');
        return Environment.NewLine == "\n"
            ? text
            : text.Replace("\n", Environment.NewLine);
    }

    public static (string Format, string Type) SplitFormatType(string? formatType)
    {
        if (string.IsNullOrEmpty(formatType))
            return (string.Empty, "VN");

        string text = MergeFieldFormat.NormalizeItem(formatType);
        if (text.Length >= 2)
        {
            string suffix = text.Substring(text.Length - 2);
            if (suffix is "VN" or "VI" or "EN")
            {
                return (text.Substring(0, text.Length - 2).Trim(), suffix == "VI" ? "VN" : suffix);
            }
        }

        return (text, "VN");
    }

    private static string ApplyDateFormat(DateTime value, string format)
    {
        return MergeFieldFormat.NormalizeItem(format) switch
        {
            MergeFieldFormat.Date => value.ToString("dd/MM/yyyy", VietnameseCulture),
            MergeFieldFormat.LongVietnameseDate => value.ToString("'Ngay' dd 'thang' MM 'nam' yyyy", VietnameseCulture),
            MergeFieldFormat.Day => value.ToString("dd", VietnameseCulture),
            MergeFieldFormat.Month => value.ToString("MM", VietnameseCulture),
            MergeFieldFormat.Year => value.ToString("yyyy", VietnameseCulture),
            _ => value.ToString(VietnameseCulture)
        };
    }

    private static string ApplyNumberFormat(decimal value, string format)
    {
        try
        {
            var (pattern, type) = SplitFormatType(format);
            CultureInfo culture = type == "EN"
                ? EnglishCulture
                : VietnameseCulture;
            NumberPatternInfo patternInfo = ReadNumberPattern(pattern);
            string dotNetPattern = patternInfo.UseGrouping ? "#,##0" : "0";
            if (patternInfo.MaximumDecimalDigits > 0)
            {
                dotNetPattern += "." +
                                 new string('0', patternInfo.MinimumDecimalDigits) +
                                 new string('#', patternInfo.MaximumDecimalDigits - patternInfo.MinimumDecimalDigits);
            }

            return value.ToString(dotNetPattern, culture);
        }
        catch
        {
            return value.ToString(VietnameseCulture);
        }
    }

    private static bool TryParseDate(string value, out DateTime result)
    {
        string text = value.Trim();
        string[] exactFormats =
        [
            "yyyy-MM-dd", "yyyy-M-d", "yyyy/MM/dd", "yyyy/M/d",
            "dd/MM/yyyy", "d/M/yyyy", "dd-MM-yyyy", "d-M-yyyy"
        ];

        if (DateTime.TryParseExact(text, exactFormats, CultureInfo.InvariantCulture,
                DateTimeStyles.AllowWhiteSpaces, out result) ||
            DateTime.TryParse(text, VietnameseCulture, DateTimeStyles.AllowWhiteSpaces, out result) ||
            DateTime.TryParse(text, EnglishCulture, DateTimeStyles.AllowWhiteSpaces, out result))
        {
            return true;
        }

        if (double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out double oaDate) &&
            oaDate >= 1 && oaDate <= DateTime.MaxValue.ToOADate())
        {
            result = DateTime.FromOADate(oaDate);
            return true;
        }

        result = default;
        return false;
    }

    private static bool TryParseNumber(string value, out decimal result)
    {
        string text = value.Trim()
            .Replace(" ", string.Empty)
            .Replace("\u00a0", string.Empty)
            .Replace("\u202f", string.Empty);
        int commaCount = text.Count(character => character == ',');
        int dotCount = text.Count(character => character == '.');

        if (commaCount > 0 && dotCount > 0)
        {
            char decimalSeparator = text.LastIndexOf(',') > text.LastIndexOf('.') ? ',' : '.';
            char groupSeparator = decimalSeparator == ',' ? '.' : ',';
            text = text.Replace(groupSeparator.ToString(), string.Empty)
                .Replace(decimalSeparator, '.');
        }
        else if (commaCount > 0)
        {
            int decimalDigits = text.Length - text.LastIndexOf(',') - 1;
            text = commaCount > 1 || decimalDigits == 3
                ? text.Replace(",", string.Empty)
                : text.Replace(',', '.');
        }
        else if (dotCount > 1)
        {
            text = text.Replace(".", string.Empty);
        }

        return decimal.TryParse(text, NumberStyles.AllowLeadingSign | NumberStyles.AllowDecimalPoint,
            CultureInfo.InvariantCulture, out result);
    }

    private static NumberPatternInfo ReadNumberPattern(string pattern)
    {
        string text = pattern.Trim();
        int dotIndex = text.LastIndexOf('.');
        int commaIndex = text.LastIndexOf(',');
        if (dotIndex < 0 && commaIndex < 0)
            return new NumberPatternInfo(false, 0, 0);

        if (dotIndex >= 0 && commaIndex >= 0)
        {
            int decimalIndex = Math.Max(dotIndex, commaIndex);
            string decimalPart = text.Substring(decimalIndex + 1);
            return new NumberPatternInfo(
                true,
                decimalPart.Count(character => character == '0'),
                decimalPart.Count(character => character is '0' or '#'));
        }

        int separatorIndex = Math.Max(dotIndex, commaIndex);
        string leadingPart = text.Substring(0, separatorIndex);
        string trailingPart = text.Substring(separatorIndex + 1);
        bool isDecimalPattern = leadingPart == "0";
        return isDecimalPattern
            ? new NumberPatternInfo(
                false,
                trailingPart.Count(character => character == '0'),
                trailingPart.Count(character => character is '0' or '#'))
            : new NumberPatternInfo(true, 0, 0);
    }

    private sealed record NumberPatternInfo(
        bool UseGrouping,
        int MinimumDecimalDigits,
        int MaximumDecimalDigits);
}
