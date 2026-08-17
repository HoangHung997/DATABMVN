using H2.Core;
using Xunit;

namespace H2.Core.Tests;

public sealed class MergeFieldCodeEditorTests
{
    [Fact]
    public void Rewrite_ChangesNameAndFormatButPreservesOtherSwitches()
    {
        string result = MergeFieldCodeEditor.Rewrite(
            " MERGEFIELD OldName \\@ \"dd/MM/yyyy\" \\* MERGEFORMAT ",
            "NewName",
            "Rutgon2,Upper");

        MergeFieldParseResult parsed = MergeFieldCodeParser.Parse(result);
        Assert.Equal("NewName", parsed.Name);
        Assert.Equal("RUTGON2,UPPER", parsed.Format);
        Assert.Contains("\\* MERGEFORMAT", result);
        Assert.DoesNotContain("dd/MM/yyyy", result);
    }

    [Fact]
    public void Rewrite_RemovesFormatWhenItIsCleared()
    {
        string result = MergeFieldCodeEditor.Rewrite(
            " MERGEFIELD OldName \\@ \"Upper\" \\* MERGEFORMAT ",
            "Field With Space",
            string.Empty);

        MergeFieldParseResult parsed = MergeFieldCodeParser.Parse(result);
        Assert.Equal("Field With Space", parsed.Name);
        Assert.Null(parsed.Format);
        Assert.Contains("\\* MERGEFORMAT", result);
    }
}

public sealed class MergeFieldFormatterTests
{
    [Theory]
    [InlineData("7", "07")]
    [InlineData("ABC", "ABC")]
    public void FormatDefault_FormatsExpectedValues(string value, string expected)
        => Assert.Equal(expected, MergeFieldFormatter.FormatDefault(value));

    [Theory]
    [InlineData("abc", "Upper", "ABC")]
    [InlineData("abc", "uPpEr", "ABC")]
    [InlineData("2026-07-29", "dd", "29")]
    [InlineData("2026-07-29", "MM", "07")]
    [InlineData("2026-01-29", "MM", "01")]
    [InlineData("2026-07-29", "yyyy", "2026")]
    [InlineData("2026-07-09", "dd/mm/yyyy", "09/07/2026")]
    public void Apply_FormatsExpectedValues(string value, string format, string expected)
        => Assert.Equal(expected, MergeFieldFormatter.Apply(value, format));

    [Fact]
    public void Apply_UsesRutgonValue()
    {
        string actual = MergeFieldFormatter.Apply("primary", "Rutgon1", new[] { "primary", "short0", "short1" });

        Assert.Equal("short1", actual);
    }

    [Fact]
    public void Apply_CanChainRutgonAndUpper()
    {
        string actual = MergeFieldFormatter.Apply("primary", "Rutgon0,Upper", new[] { "primary", "short0" });

        Assert.Equal("SHORT0", actual);
    }

    [Theory]
    [InlineData("Dong 1_x000d__x000a_Dong 2")]
    [InlineData("Dong 1_x000A_Dong 2")]
    [InlineData("Dong 1_x005F_x000A_Dong 2")]
    public void Apply_DecodesLeakedOpenXmlLineBreaksBeforeWritingWord(string value)
    {
        string actual = MergeFieldFormatter.Apply(value, null);

        Assert.Equal($"Dong 1{Environment.NewLine}Dong 2", actual);
        Assert.DoesNotContain("_x000", actual, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void Apply_DecodesLineBreaksFromSelectedRutgonValue()
    {
        string actual = MergeFieldFormatter.Apply(
            "primary",
            "Rutgon0",
            new[] { "primary", "Dong 1_x000d__x000a_Dong 2" });

        Assert.Equal($"Dong 1{Environment.NewLine}Dong 2", actual);
    }

    [Theory]
    [InlineData("1234567", "#.###VN", "1.234.567")]
    [InlineData("1234567", "#.###", "1.234.567")]
    [InlineData("1234567", "#.##vn", "1.234.567")]
    [InlineData("1234567", "#.###EN", "1,234,567")]
    [InlineData("1234567", "#,##0Vi", "1.234.567")]
    [InlineData("1234567", "#,##0en", "1,234,567")]
    [InlineData("1234567.89", "#.###,00VN", "1.234.567,89")]
    [InlineData("1234567.89", "#,###.00EN", "1,234,567.89")]
    [InlineData("12.5", "0.00VN", "12,50")]
    public void Apply_FormatsVietnameseAndEnglishNumbers(string value, string format, string expected)
        => Assert.Equal(expected, MergeFieldFormatter.Apply(value, format));

    [Fact]
    public void Apply_FormatsExcelSerialDate()
    {
        string serial = new DateTime(2026, 7, 29).ToOADate().ToString(System.Globalization.CultureInfo.InvariantCulture);

        Assert.Equal("29/07/2026", MergeFieldFormatter.Apply(serial, "DD/MM/YYYY"));
    }

    [Theory]
    [InlineData("#,##0Vi", "#,##0", "VN")]
    [InlineData("#,##0VN", "#,##0", "VN")]
    [InlineData("#,##0En", "#,##0", "EN")]
    public void SplitFormatType_ReadsCultureSuffix(string input, string expectedFormat, string expectedType)
    {
        var result = MergeFieldFormatter.SplitFormatType(input);

        Assert.Equal(expectedFormat, result.Format);
        Assert.Equal(expectedType, result.Type);
    }
}

public sealed class MergeFieldFormatTests
{
    [Theory]
    [InlineData("Rutgon0,Upper", "RUTGON0,UPPER")]
    [InlineData(" dd/mm/yyyy ", "DD/MM/YYYY")]
    [InlineData("#.###vi", "#.###VN")]
    [InlineData("Rutgon1,#,##0en", "RUTGON1,#,##0EN")]
    public void Normalize_CanonicalizesUserEnteredFormats(string input, string expected)
        => Assert.Equal(expected, MergeFieldFormat.Normalize(input));
}

public sealed class MergeFieldCodeParserTests
{
    [Fact]
    public void Parse_ReadsBasicMergeField()
    {
        MergeFieldParseResult result = MergeFieldCodeParser.Parse(" MERGEFIELD TenDuAn ");

        Assert.True(result.IsMergeField);
        Assert.Equal("TenDuAn", result.Name);
    }

    [Fact]
    public void Parse_ReadsMergeFieldFormat()
    {
        MergeFieldParseResult result = MergeFieldCodeParser.Parse(" MERGEFIELD Ngay \\@ \"dd/MM/yyyy\" ");

        Assert.True(result.IsMergeField);
        Assert.Equal("Ngay", result.Name);
        Assert.Equal("DD/MM/YYYY", result.Format);
    }

    [Fact]
    public void Parse_KeepsRutgonFormat()
    {
        MergeFieldParseResult result = MergeFieldCodeParser.Parse(" MERGEFIELD GiaTri \\@ \"Rutgon0,Upper\" \\* MERGEFORMAT ");

        Assert.Equal("RUTGON0,UPPER", result.Format);
    }

    [Fact]
    public void Parse_ReadsQuotedFieldName()
    {
        MergeFieldParseResult result = MergeFieldCodeParser.Parse(" MERGEFIELD \"Ten Du An\" \\* MERGEFORMAT ");

        Assert.Equal("Ten Du An", result.Name);
    }

    [Fact]
    public void Parse_ReturnsNonMergeField()
    {
        MergeFieldParseResult result = MergeFieldCodeParser.Parse(" DATE \\@ \"dd/MM/yyyy\" ");

        Assert.False(result.IsMergeField);
    }
}

public sealed class FieldValueMapTests
{
    [Fact]
    public void TryGetValues_IgnoresFieldNameCase()
    {
        var map = new FieldValueMap(new[]
        {
            new KeyValuePair<string, IReadOnlyList<string>>("TenDuAn", new[] { "value" })
        });

        bool found = map.TryGetValues("tenduan", out IReadOnlyList<string> values);

        Assert.True(found);
        Assert.Equal("value", values[0]);
    }

    [Fact]
    public void TryGetValues_UsesDomainAliasWhenFieldIsMissing()
    {
        var map = new FieldValueMap(new[]
        {
            new KeyValuePair<string, IReadOnlyList<string>>("DVTC_Ten", new[] { "Contractor Name" })
        });

        bool found = map.TryGetValues("NhaThau_Ten", out IReadOnlyList<string> values);

        Assert.True(found);
        Assert.Equal("Contractor Name", values[0]);
    }

    [Fact]
    public void TryGetValues_PrefersExactFieldOverAlias()
    {
        var map = new FieldValueMap(new[]
        {
            new KeyValuePair<string, IReadOnlyList<string>>("NhaThau_Ten", new[] { "Exact" }),
            new KeyValuePair<string, IReadOnlyList<string>>("DVTC_Ten", new[] { "Alias" })
        });

        bool found = map.TryGetValues("NhaThau_Ten", out IReadOnlyList<string> values);

        Assert.True(found);
        Assert.Equal("Exact", values[0]);
    }

    [Fact]
    public void ToDictionaryIncludingAliases_AddsCanonicalAliasValue()
    {
        var map = new FieldValueMap(new[]
        {
            new KeyValuePair<string, IReadOnlyList<string>>("DVTC_Ten", new[] { "Contractor Name" })
        });

        IReadOnlyDictionary<string, IReadOnlyList<string>> values = map.ToDictionaryIncludingAliases();

        Assert.True(values.ContainsKey("DVTC_Ten"));
        Assert.True(values.ContainsKey("NhaThau_Ten"));
        Assert.Equal("Contractor Name", values["NhaThau_Ten"][0]);
    }
}
