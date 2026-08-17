using System.Text.RegularExpressions;

namespace H2.Core;

public sealed record EditableWordField(
    int Index,
    string Name,
    string? Format,
    string RawCode,
    string? Location = null,
    string? ResultText = null);

public sealed record WordFieldSelection(
    int? Index,
    string Name,
    string? Format,
    string? Location = null,
    string? ResultText = null);

public static class MergeFieldCodeEditor
{
    private static readonly Regex NamePattern = new(
        @"(\bMERGEFIELD\s+)(?:""[^""]+""|[^\s\\]+)",
        RegexOptions.IgnoreCase);

    private static readonly Regex FormatPattern = new(
        @"\s*\\@\s*(?:""[^""]*""|[^\s\\]+)",
        RegexOptions.IgnoreCase);

    public static string Rewrite(string rawCode, string name, string? format)
    {
        if (string.IsNullOrWhiteSpace(name))
            throw new ArgumentException("Merge field name is required.", nameof(name));

        string source = rawCode ?? string.Empty;
        if (!NamePattern.IsMatch(source))
            throw new ArgumentException("The field code is not a MERGEFIELD.", nameof(rawCode));

        string nameToken = QuoteToken(name.Trim());
        string rewritten = NamePattern.Replace(source, match => match.Groups[1].Value + nameToken, 1);
        rewritten = FormatPattern.Replace(rewritten, string.Empty, 1);

        string trimmedFormat = MergeFieldFormat.Normalize(format);
        if (trimmedFormat.Length == 0)
            return rewritten;

        int trailingWhitespace = rewritten.Length;
        while (trailingWhitespace > 0 && char.IsWhiteSpace(rewritten[trailingWhitespace - 1]))
            trailingWhitespace--;

        string formatSwitch = $" \\@ \"{trimmedFormat.Replace("\"", "\"\"")}\"";
        return rewritten.Insert(trailingWhitespace, formatSwitch);
    }

    private static string QuoteToken(string value)
        => value.Any(character => char.IsWhiteSpace(character) || character == '\\' || character == '"')
            ? $"\"{value.Replace("\"", "\"\"")}\""
            : value;
}
