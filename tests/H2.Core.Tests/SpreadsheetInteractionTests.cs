using H2.Core;
using Xunit;

namespace H2.Core.Tests;

public sealed class SpreadsheetInteractionTests
{
    [Fact]
    public void CommandState_SeparatesSelectionEditingCommitAndCancel()
    {
        var state = new SpreadsheetCommandState();
        state.Select(new SpreadsheetCellPosition(3, 2));
        state.BeginEdit("=SUM(A1:A3)");

        Assert.True(state.IsFormulaEditing);
        Assert.Equal(new SpreadsheetCellPosition(3, 2), state.EditCell);

        state.SetEditBuffer("=SUM(B1:B3)");
        Assert.Equal("=SUM(B1:B3)", state.Commit());
        Assert.False(state.IsEditing);

        state.BeginEdit("old", replace: true, initialText: "n");
        state.SetEditBuffer("new");
        Assert.Equal("old", state.Cancel());
    }

    [Fact]
    public void FormulaParser_FindsLocalAbsoluteRangeAndQuotedSheetReferences()
    {
        IReadOnlyList<SpreadsheetFormulaReference> references =
            SpreadsheetFormulaParser.FindReferences("=SUM($B$2:C4)+'Sheet data'!D8");

        Assert.Equal(2, references.Count);
        Assert.Equal(new SpreadsheetCellPosition(1, 1), references[0].Start);
        Assert.Equal(new SpreadsheetCellPosition(3, 2), references[0].End);
        Assert.Null(references[0].SheetName);
        Assert.Equal("Sheet data", references[1].SheetName);
        Assert.Equal(new SpreadsheetCellPosition(7, 3), references[1].Start);
    }

    [Fact]
    public void FormulaReference_ConvertsAcrossMultiLetterColumns()
    {
        Assert.True(SpreadsheetFormulaParser.TryParseCell("$AA$42", out SpreadsheetCellPosition position));
        Assert.Equal(new SpreadsheetCellPosition(41, 26), position);
        Assert.Equal("AA42", SpreadsheetFormulaParser.ToCellReference(position));
        Assert.Equal("ZZ", SpreadsheetFormulaParser.ToColumnName(701));
        Assert.Equal("AAA", SpreadsheetFormulaParser.ToColumnName(702));
    }

    [Fact]
    public void FunctionCatalog_SuggestsExcelFunctionsFromCaretPrefix()
    {
        string input = "=1+SU";
        string prefix = SpreadsheetFormulaParser.GetFunctionPrefix(input, input.Length);
        IReadOnlyList<SpreadsheetFunctionInfo> suggestions = SpreadsheetFunctionCatalog.Suggest(prefix);

        Assert.Equal("SU", prefix);
        Assert.Contains(suggestions, function => function.Name == "SUM");
        Assert.Contains(suggestions, function => function.Name == "SUMIFS");
    }

    [Fact]
    public void CommandState_InsertsPointedReferenceAtCaret()
    {
        var state = new SpreadsheetCommandState();
        state.Select(new SpreadsheetCellPosition(4, 1));
        state.BeginEdit("", replace: true, initialText: "=SUM(");

        state.InsertReference("C8", 5, 0);

        Assert.Equal("=SUM(C8", state.EditBuffer);
        Assert.True(state.IsFormulaEditing);
    }

    [Fact]
    public void ClipboardCodec_RoundTripsTabsQuotesAndMultilineCells()
    {
        IReadOnlyList<IReadOnlyList<string>> source =
        [
            new[] { "A", "B\tC", "line 1\r\nline 2" },
            new[] { "quoted \"value\"", string.Empty, "3" }
        ];

        string encoded = SpreadsheetClipboardCodec.Encode(source);
        IReadOnlyList<IReadOnlyList<string>> decoded = SpreadsheetClipboardCodec.Decode(encoded);

        Assert.Equal(source.Count, decoded.Count);
        Assert.Equal(source[0], decoded[0]);
        Assert.Equal(source[1], decoded[1]);
    }

    [Fact]
    public void ClipboardCodec_DecodesExcelStyleTrailingLineBreakWithoutBlankRow()
    {
        IReadOnlyList<IReadOnlyList<string>> decoded =
            SpreadsheetClipboardCodec.Decode("A\tB\r\nC\tD\r\n");

        Assert.Equal(2, decoded.Count);
        Assert.Equal(new[] { "A", "B" }, decoded[0]);
        Assert.Equal(new[] { "C", "D" }, decoded[1]);
    }

    [Fact]
    public void FormulaTranslator_AdjustsOnlyRelativeA1Parts()
    {
        string translated = SpreadsheetFormulaTranslator.Translate(
            "=SUM(A1:B3)+$C4+D$5+$E$6+'Sheet data'!F7",
            rowOffset: 2,
            columnOffset: 1);

        Assert.Equal("=SUM(B3:C5)+$C6+E$5+$E$6+'Sheet data'!G9", translated);
    }

    [Fact]
    public void FormulaTranslator_DoesNotChangeReferencesInsideTextLiterals()
    {
        string translated = SpreadsheetFormulaTranslator.Translate(
            "=IF(A1=\"B2\",C3,\"A1\")",
            rowOffset: 1,
            columnOffset: 2);

        Assert.Equal("=IF(C2=\"B2\",E4,\"A1\")", translated);
    }
}
