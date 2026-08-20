using System.Reflection;
using Avalonia.Controls;
using Avalonia.Input;
using H2.Desktop.Controls;
using H2.Desktop.ViewModels;
using H2.Documents;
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
    public void NativeViewport_ZoomClampsSnapsAndKeepsSavedColumnWidths()
    {
        var cell = new SpreadsheetCellViewModel(
            -1,
            0,
            "Field",
            null,
            new WorkbookCellFormat(0),
            (_, _, _) => { });
        var row = new SpreadsheetRowViewModel(0, [cell], 24, (_, _) => { });
        var viewport = new VirtualSpreadsheetViewport();
        viewport.SetSheet("TTC", ["Field"], [row], [125], null);

        viewport.SetZoomPercent(137);
        Assert.Equal(140, viewport.ZoomPercent);
        Assert.Equal(125, viewport.GetColumnWidths()[0]);

        viewport.SetZoomPercent(10);
        Assert.Equal(50, viewport.ZoomPercent);
        viewport.SetZoomPercent(250);
        Assert.Equal(200, viewport.ZoomPercent);
        Assert.Equal(125, viewport.GetColumnWidths()[0]);
    }

    [Fact]
    public void NativeViewport_CellEditorUsesTheVisibleZoomedFontSize()
    {
        var cell = new SpreadsheetCellViewModel(
            -1,
            0,
            "Zoomed text",
            null,
            new WorkbookCellFormat(0, FontSize: 12),
            (_, _, _) => { });
        var row = new SpreadsheetRowViewModel(0, [cell], 24, (_, _) => { });
        var viewport = new VirtualSpreadsheetViewport();
        viewport.SetSheet("TTC", ["Field"], [row], [125], null);
        viewport.SetZoomPercent(150);

        typeof(VirtualSpreadsheetViewport)
            .GetMethod("BeginEdit", BindingFlags.Instance | BindingFlags.NonPublic)!
            .Invoke(viewport, [false, null]);
        var editor = (TextBox)typeof(VirtualSpreadsheetViewport)
            .GetField("_editor", BindingFlags.Instance | BindingFlags.NonPublic)!
            .GetValue(viewport)!;

        Assert.Equal(18, editor.FontSize);

        viewport.SetZoomPercent(200);
        Assert.Equal(24, editor.FontSize);
        Assert.Equal(12, cell.FontSizeValue);
    }

    [Fact]
    public void PrepareForSheetChange_CommitsActiveFormulaBarEdit()
    {
        string? changedInput = null;
        var cell = new SpreadsheetCellViewModel(
            -1,
            0,
            "Before",
            null,
            new WorkbookCellFormat(0),
            (_, _, input) => changedInput = input);
        var row = new SpreadsheetRowViewModel(0, [cell], 24, (_, _) => { });
        var viewport = new VirtualSpreadsheetViewport();
        viewport.SetSheet("TTC", ["Field"], [row], [125], null);

        viewport.BeginFormulaBarReferenceMode("Saved before tab switch");
        viewport.PrepareForSheetChange();

        Assert.Equal("Saved before tab switch", cell.Input);
        Assert.Equal("Saved before tab switch", changedInput);
    }

    [Fact]
    public void NativeEditor_EnterCommitsWhileAltEnterInsertsLineBreak()
    {
        var cell = new SpreadsheetCellViewModel(
            -1,
            0,
            "Before",
            null,
            new WorkbookCellFormat(0),
            (_, _, _) => { });
        var row = new SpreadsheetRowViewModel(0, [cell], 48, (_, _) => { });
        var viewport = new VirtualSpreadsheetViewport();
        viewport.SetSheet("TTC", ["Field"], [row], [180], null);

        BeginViewportEdit(viewport);
        TextBox editor = GetViewportEditor(viewport);
        editor.Text = "Line 1";
        editor.CaretIndex = editor.Text.Length;
        InvokeEditorKey(viewport, editor, Key.Enter, KeyModifiers.Alt);

        Assert.True(editor.IsVisible);
        Assert.Equal($"Line 1{Environment.NewLine}", editor.Text);
        Assert.Equal("Before", cell.Value);

        editor.Text += "Line 2";
        InvokeEditorKey(viewport, editor, Key.Enter, KeyModifiers.None);

        Assert.False(editor.IsVisible);
        Assert.Equal($"Line 1{Environment.NewLine}Line 2", cell.Value);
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
        Assert.Equal("#DBEAFE", cell.MainBackgroundColor);
    }

    [Fact]
    public void NativeViewport_FilterMatchesOnlyColumnBWithoutChangingRows()
    {
        SpreadsheetRowViewModel[] rows =
        [
            CreateRow(0, "TenDuAn", "Project"),
            CreateRow(1, "DiaDiem", "Ha Noi"),
            CreateRow(2, "Nguon_Von", "State budget")
        ];
        var viewport = new VirtualSpreadsheetViewport();
        viewport.SetSheet("TTC", ["A", "B"], rows, [120, 180], null);

        viewport.SetRowFilter("ha noi");

        Assert.Equal("ha noi", viewport.RowFilterText);
        Assert.Equal(1, viewport.VisibleRowCount);
        Assert.Equal(3, rows.Length);
        Assert.Equal(1, viewport.CurrentGridRow);

        viewport.SetRowFilter("TenDuAn");
        Assert.Equal(0, viewport.VisibleRowCount);

        viewport.SetRowFilter("missing");
        Assert.Equal(0, viewport.VisibleRowCount);
        Assert.Equal(3, rows.Length);

        viewport.SetRowFilter(string.Empty);
        Assert.Equal(3, viewport.VisibleRowCount);
    }

    [Fact]
    public void NativeViewport_RibbonFormatAppliesToWholeSelectionSource()
    {
        SpreadsheetRowViewModel row = CreateRow(0, "Field", "Value");
        var viewport = new VirtualSpreadsheetViewport();
        viewport.SetSheet("TTC", ["A", "B"], [row], [120, 180], null);
        viewport.ApplyFormatToSelection(new WorkbookCellFormatEdit(
            "",
            "",
            FontName: "Arial",
            VerticalAlignment: "top",
            NumberFormat: "#,##0",
            Bold: true));

        Assert.Equal("Arial", row.Cells[0].Format.FontName);
        Assert.Equal("top", row.Cells[0].Format.VerticalAlignment);
        Assert.Equal("#,##0", row.Cells[0].Format.NumberFormat);
        Assert.True(row.Cells[0].Format.Bold);
    }

    private static SpreadsheetRowViewModel CreateRow(int rowIndex, string first, string second)
    {
        SpreadsheetCellViewModel[] cells =
        [
            new(rowIndex, 0, first, null, new WorkbookCellFormat(0), (_, _, _) => { }),
            new(rowIndex, 1, second, null, new WorkbookCellFormat(0), (_, _, _) => { })
        ];
        return new SpreadsheetRowViewModel(rowIndex + 1, cells, 24, (_, _) => { });
    }

    private static void BeginViewportEdit(VirtualSpreadsheetViewport viewport)
        => typeof(VirtualSpreadsheetViewport)
            .GetMethod("BeginEdit", BindingFlags.Instance | BindingFlags.NonPublic)!
            .Invoke(viewport, [false, null]);

    private static TextBox GetViewportEditor(VirtualSpreadsheetViewport viewport)
        => (TextBox)typeof(VirtualSpreadsheetViewport)
            .GetField("_editor", BindingFlags.Instance | BindingFlags.NonPublic)!
            .GetValue(viewport)!;

    private static void InvokeEditorKey(
        VirtualSpreadsheetViewport viewport,
        TextBox editor,
        Key key,
        KeyModifiers modifiers)
        => typeof(VirtualSpreadsheetViewport)
            .GetMethod("Editor_KeyDown", BindingFlags.Instance | BindingFlags.NonPublic)!
            .Invoke(viewport, [editor, new KeyEventArgs { Key = key, KeyModifiers = modifiers }]);
}
