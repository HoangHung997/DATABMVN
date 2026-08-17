using System.Text;

namespace H2.Documents;

internal static class OpenXmlTextCodec
{
    public static string Decode(string? value)
    {
        string text = value ?? string.Empty;
        StringBuilder? decoded = null;
        int copyFrom = 0;

        for (int index = 0; index + 6 < text.Length; index++)
        {
            if (!TryDecodeEscape(text, index, out char character))
                continue;

            decoded ??= new StringBuilder(text.Length);
            decoded.Append(text, copyFrom, index - copyFrom);
            decoded.Append(character);
            index += 6;
            copyFrom = index + 1;
        }

        if (decoded == null)
            return NormalizeLineEndings(text);

        decoded.Append(text, copyFrom, text.Length - copyFrom);
        return NormalizeLineEndings(decoded.ToString());
    }

    private static bool TryDecodeEscape(string value, int index, out char character)
    {
        character = default;
        if (value[index] != '_' ||
            (value[index + 1] != 'x' && value[index + 1] != 'X') ||
            value[index + 6] != '_')
        {
            return false;
        }

        int code = 0;
        for (int offset = 2; offset <= 5; offset++)
        {
            int digit = HexDigit(value[index + offset]);
            if (digit < 0)
                return false;

            code = (code * 16) + digit;
        }

        character = (char)code;
        return true;
    }

    private static int HexDigit(char value)
    {
        if (value is >= '0' and <= '9')
            return value - '0';
        if (value is >= 'a' and <= 'f')
            return value - 'a' + 10;
        if (value is >= 'A' and <= 'F')
            return value - 'A' + 10;

        return -1;
    }

    private static string NormalizeLineEndings(string value)
    {
        if (!value.Contains('\r') && !value.Contains('\n'))
            return value;

        while (value.Contains("\r\r\n", StringComparison.Ordinal))
            value = value.Replace("\r\r\n", "\r\n", StringComparison.Ordinal);

        value = value.Replace("\r\n", "\n", StringComparison.Ordinal)
            .Replace('\r', '\n');

        return Environment.NewLine == "\n"
            ? value
            : value.Replace("\n", Environment.NewLine, StringComparison.Ordinal);
    }
}
