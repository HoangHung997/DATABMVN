namespace H2.Core;

public static class MergeFieldCodeParser
{
    private const string Keyword = "MERGEFIELD";

    public static MergeFieldParseResult Parse(string? fieldCode)
    {
        string raw = fieldCode ?? string.Empty;
        string text = raw.Trim();

        int keywordIndex = text.IndexOf(Keyword, StringComparison.OrdinalIgnoreCase);
        if (keywordIndex < 0)
            return MergeFieldParseResult.NotMergeField(raw);

        int index = keywordIndex + Keyword.Length;
        SkipWhiteSpace(text, ref index);

        string? name = ReadToken(text, ref index);
        if (string.IsNullOrWhiteSpace(name))
            return MergeFieldParseResult.NotMergeField(raw);

        string? rawFormat = ReadSwitchValue(text, @"\@");
        string? format = string.IsNullOrWhiteSpace(rawFormat)
            ? null
            : MergeFieldFormat.Normalize(rawFormat);
        return new MergeFieldParseResult(true, name, format, raw);
    }

    private static string? ReadSwitchValue(string text, string switchName)
    {
        int index = text.IndexOf(switchName, StringComparison.OrdinalIgnoreCase);
        if (index < 0)
            return null;

        index += switchName.Length;
        SkipWhiteSpace(text, ref index);

        return ReadToken(text, ref index);
    }

    private static string? ReadToken(string text, ref int index)
    {
        if (index >= text.Length)
            return null;

        if (text[index] == '"')
            return ReadQuotedToken(text, ref index);

        int start = index;
        while (index < text.Length && !char.IsWhiteSpace(text[index]) && text[index] != '\\')
            index++;

        return text.Substring(start, index - start).Trim();
    }

    private static string ReadQuotedToken(string text, ref int index)
    {
        index++;
        int start = index;

        while (index < text.Length && text[index] != '"')
            index++;

        string value = text.Substring(start, Math.Min(index, text.Length) - start);

        if (index < text.Length && text[index] == '"')
            index++;

        return value.Trim();
    }

    private static void SkipWhiteSpace(string text, ref int index)
    {
        while (index < text.Length && char.IsWhiteSpace(text[index]))
            index++;
    }
}
