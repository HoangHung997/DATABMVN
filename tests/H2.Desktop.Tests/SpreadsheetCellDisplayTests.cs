using System.Reflection;
using Avalonia.Controls;
using H2.Desktop.Controls;
using H2.Desktop.Services;
using H2.Desktop.ViewModels;
using H2.Documents;
using NeraSpreadSheet.Avalonia;
using NeraSpreadSheet.Commands;
using NeraSpreadSheet.Core;
using NeraSpreadSheet.Editing;
using NeraSpreadSheet.Ribbon.Core;
using Xunit;

namespace H2.Desktop.Tests;

public sealed class SpreadsheetCellDisplayTests
{
    [Fact]
    public void FormulaEdit_KeepsCachedValueInCellAndFormulaInInput()
    {
        string? changedInput = null;
        var cell = new SpreadsheetCellViewModel(
            0,
            1,
            "125000",
            "SUM(C2:C10)",
            new WorkbookCellFormat(0),
            (_, _, input) => changedInput = input);

        Assert.Equal("125000", cell.DisplayValue);
        Assert.Equal("=SUM(C2:C10)", cell.Input);
        cell.Input = "=SUM(D2:D10)";
        Assert.Equal("125000", cell.DisplayValue);
        Assert.Equal("=SUM(D2:D10)", cell.Input);
        Assert.Equal("=SUM(D2:D10)", changedInput);
    }

    [Fact]
    public void NeraViewport_ZoomDoesNotChangeSavedColumnWidth()
    {
        (SpreadsheetSession session, Worksheet sheet) = CreateSession();
        sheet.Dimensions.SetColumnWidth(0, 125);
        var viewport = new NeraSpreadsheetControl { Session = session, Zoom = 1.4 };

        Assert.Equal(1.4, viewport.Zoom);
        Assert.Equal(125, sheet.Dimensions.GetColumnWidth(0));
        Assert.Throws<ArgumentOutOfRangeException>(() => viewport.Zoom = 0.1);
        Assert.Throws<ArgumentOutOfRangeException>(() => viewport.Zoom = 4.1);
    }

    [Fact]
    public void NeraViewport_CellEditorUsesVisibleZoomedFontSize()
    {
        (SpreadsheetSession session, Worksheet sheet) = CreateSession();
        int styleId = session.Workbook.Styles.Intern(new CellStyle
        {
            Font = new CellFontStyle { Family = "Arial", Size = 12 }
        });
        sheet.SetCell(
            default,
            new CellData(CellValue.FromText("Zoomed text"), styleId: styleId));
        var viewport = new NeraSpreadsheetControl { Session = session, Zoom = 1.5 };

        Assert.True(viewport.BeginEdit(focusEditor: false));
        var editor = (TextBox)typeof(NeraSpreadsheetControl)
            .GetField("_editor", BindingFlags.Instance | BindingFlags.NonPublic)!
            .GetValue(viewport)!;
        InvokePrivate(viewport, "ApplyEditorStyle");
        Assert.Equal(18, editor.FontSize);

        viewport.Zoom = 2;
        InvokePrivate(viewport, "ApplyEditorStyle");
        Assert.Equal(24, editor.FontSize);
        Assert.Equal(12, session.Styles.ActiveCellStyle.Font.Size);
    }

    [Fact]
    public void NeraFormulaBarDraft_CommitsIntoTheSharedSession()
    {
        (SpreadsheetSession session, Worksheet sheet) = CreateSession();
        sheet.SetValue(new CellAddress(0, 0), 2d);
        sheet.SetValue(new CellAddress(1, 0), 3d);
        session.Selection.SetActiveCell(new CellAddress(2, 0));
        var viewport = new NeraSpreadsheetControl { Session = session };

        Assert.True(viewport.BeginEdit(focusEditor: false));
        Assert.True(viewport.UpdateEditorDraft("=SUM(A1:A2)", 11, 11));
        Assert.True(viewport.CommitEditor());

        Assert.Equal("=SUM(A1:A2)", sheet.GetFormula(new CellAddress(2, 0)));
        Assert.Equal(5d, sheet.GetValue(new CellAddress(2, 0)));
    }

    [Fact]
    public void NeraEditor_PreservesMultilineTextOnCommit()
    {
        (SpreadsheetSession session, Worksheet sheet) = CreateSession();
        var viewport = new NeraSpreadsheetControl { Session = session };
        string text = $"Line 1{Environment.NewLine}Line 2";

        Assert.True(viewport.BeginEdit(focusEditor: false));
        viewport.SetEditorText(text);
        Assert.True(viewport.CommitEditor());

        Assert.Equal(text, sheet.GetValue(default));
    }

    [Fact]
    public void SavedCellDelta_UpdatesInPlaceWithoutCreatingAnotherEdit()
    {
        int editCount = 0;
        var cell = new SpreadsheetCellViewModel(
            0,
            1,
            "Old cache",
            "UPPER(A2)",
            new WorkbookCellFormat(0),
            (_, _, _) => editCount++);

        cell.IsMainSelected = true;
        bool changed = cell.ApplySavedValue("NEW CACHE", "UPPER(A2)");
        bool unchanged = cell.ApplySavedValue("NEW CACHE", "UPPER(A2)");

        Assert.True(changed);
        Assert.False(unchanged);
        Assert.Equal("NEW CACHE", cell.DisplayValue);
        Assert.Equal("=UPPER(A2)", cell.Input);
        Assert.Equal(0, editCount);
        Assert.True(cell.IsMainSelected);
    }

    [Fact]
    public void NeraFilter_MatchesColumnBAndKeepsExcelRowCoordinates()
    {
        (SpreadsheetSession session, Worksheet sheet) = CreateSession();
        sheet.SetValue(new CellAddress(0, 0), "Field");
        sheet.SetValue(new CellAddress(0, 1), "Value");
        sheet.SetValue(new CellAddress(1, 0), "TenDuAn");
        sheet.SetValue(new CellAddress(1, 1), "Project");
        sheet.SetValue(new CellAddress(2, 0), "DiaDiem");
        sheet.SetValue(new CellAddress(2, 1), "Ha Noi");
        sheet.SetValue(new CellAddress(3, 0), "Nguon_Von");
        sheet.SetValue(new CellAddress(3, 1), "State budget");
        session.WorksheetFilter.SetRange(new CellRange(default, new CellAddress(3, 1)));
        session.WorksheetFilter.ApplyCustomFilter(
            1,
            new TableFilterCondition(
                TableFilterComparisonOperator.Contains,
                CellValue.FromText("ha noi")));

        WorksheetSnapshot snapshot = WorksheetSnapshot.Capture(sheet);
        Assert.True(snapshot.IsRowVisible(0));
        Assert.False(snapshot.IsRowVisible(1));
        Assert.True(snapshot.IsRowVisible(2));
        Assert.False(snapshot.IsRowVisible(3));
    }

    [Fact]
    public void NeraRibbonFormat_AppliesToWholeSelection()
    {
        (SpreadsheetSession session, Worksheet sheet) = CreateSession();
        session.Selection.Select(new CellRange(default, new CellAddress(1, 1)));
        session.Styles.ApplyToSelection(
            style => style with
            {
                Font = style.Font with { Family = "Arial", Weight = 700 },
                Alignment = style.Alignment with { Vertical = CellVerticalAlignment.Top },
                NumberFormat = new CellNumberFormatStyle { FormatCode = "#,##0" }
            },
            "Test format");

        for (int row = 0; row <= 1; row++)
        {
            for (int column = 0; column <= 1; column++)
            {
                CellStyle style = sheet.GetEffectiveStyle(
                    new CellAddress(row, column),
                    session.Workbook.Styles);
                Assert.Equal("Arial", style.Font.Family);
                Assert.Equal(700, style.Font.Weight);
                Assert.Equal(CellVerticalAlignment.Top, style.Alignment.Vertical);
                Assert.Equal("#,##0", style.NumberFormat.FormatCode);
            }
        }
    }

    [Fact]
    public async Task NeraDocumentShell_UsesCompactHomeRibbonAndPreservesWorksheetSelection()
    {
        (SpreadsheetSession session, Worksheet first) = CreateSession();
        Worksheet second = session.Workbook.AddWorksheet("DL");
        using var shell = new NeraSpreadsheetDocumentShell { Session = session };
        int saveRequests = 0;
        shell.SaveRequested += (_, _) => saveRequests++;

        Assert.Same(session, shell.Spreadsheet.Session);
        CommandRegistry registry = (CommandRegistry)typeof(NeraSpreadsheetDocumentShell)
            .GetMethod(
                "CreateFullRibbonCommandRegistry",
                BindingFlags.Instance | BindingFlags.NonPublic)!
            .Invoke(shell, [session])!;
        RibbonDefinition definition = (RibbonDefinition)typeof(NeraSpreadsheetDocumentShell)
            .GetMethod(
                "CreateHomeRibbonDefinition",
                BindingFlags.Instance | BindingFlags.NonPublic)!
            .Invoke(shell, null)!;
        var runtime = new RibbonRuntimeController(definition, registry);
        Assert.Equal(["home"], definition.Tabs.Select(tab => tab.Id));
        Assert.Single(runtime.Snapshot.Tabs);
        Assert.Single(definition.QuickAccessToolbar);
        Assert.Empty(definition.Backstage);
        Assert.True(await runtime.TryActivateAsync("Document.Save"));
        Assert.Equal(1, saveRequests);

        session.Selection.SetActiveCell(new CellAddress(4, 2));
        Assert.True(shell.ActivateWorksheet(second.Name));
        session.Selection.SetActiveCell(new CellAddress(8, 5));
        Assert.True(shell.ActivateWorksheet(first.Name));

        Assert.Same(first, session.ActiveWorksheet);
        Assert.Equal(new CellAddress(4, 2), session.Selection.ActiveCell);
    }

    [Fact]
    public void NeraOpenXml_LoadsConfiguredRealWorkbookForDocument()
    {
        string? path = Environment.GetEnvironmentVariable("H2_REAL_FORMULA_WORKBOOK");
        if (string.IsNullOrWhiteSpace(path) || !File.Exists(path))
            return;

        using var host = new NeraWorkbookSessionHost();
        SpreadsheetSession session = host.Load(File.ReadAllBytes(path));

        Assert.NotEmpty(session.Workbook.Worksheets);
        Assert.NotNull(session.ActiveWorksheet);
    }

    private static (SpreadsheetSession Session, Worksheet Sheet) CreateSession()
    {
        var workbook = new Workbook(createDefaultWorksheet: false);
        Worksheet worksheet = workbook.AddWorksheet("TTC");
        return (new SpreadsheetSession(workbook, worksheet), worksheet);
    }

    private static void InvokePrivate(NeraSpreadsheetControl control, string method)
        => typeof(NeraSpreadsheetControl)
            .GetMethod(method, BindingFlags.Instance | BindingFlags.NonPublic)!
            .Invoke(control, null);
}
