using System.Security.Cryptography;
using System.Text.Json;
using DocumentFormat.OpenXml.Packaging;
using H2.Desktop.Services;
using H2.Documents;
using S = DocumentFormat.OpenXml.Spreadsheet;

if (args.Length < 2)
{
    Console.Error.WriteLine("Usage: H2.LibreOfficeKitVerifier <LibreOffice root> <workbook>");
    return 2;
}

string runtimeRoot = Path.GetFullPath(args[0]);
string sourcePath = Path.GetFullPath(args[1]);
string formatMode = args.Length >= 3 ? args[2].Trim().ToLowerInvariant() : "all";
LibreOfficeKitRuntime? runtime =
    LibreOfficeKitRuntimeLocator.FindInCandidate(runtimeRoot, "sofficeapp.dll", "verification runtime") ??
    LibreOfficeKitRuntimeLocator.FindInCandidate(runtimeRoot, "mergedlo.dll", "verification runtime");
if (runtime == null)
    throw new FileNotFoundException("LibreOfficeKit native library was not found.", runtimeRoot);

string outputFolder = Path.Combine(
    Path.GetDirectoryName(sourcePath)!,
    ".h2-lok-verification");
Directory.CreateDirectory(outputFolder);
string workbookCopy = Path.Combine(
    outputFolder,
    Path.GetFileNameWithoutExtension(sourcePath) + $"-lok-{formatMode}-copy.dlda");
string exportedCopy = Path.Combine(
    outputFolder,
    Path.GetFileNameWithoutExtension(sourcePath) + $"-lok-{formatMode}-export.xlsx");
File.Copy(sourcePath, workbookCopy, true);
int sourceFormulaCount = CountFormulas(workbookCopy);

Console.Error.WriteLine("Opening LibreOfficeKit session...");
using LibreOfficeKitSession session = LibreOfficeKitSession.Open(
    runtime,
    workbookCopy,
    Console.Error.WriteLine);
Console.Error.WriteLine("Reading sheet list...");
IReadOnlyList<string> sheets = session.GetPartNames();
int ttcIndex = sheets.ToList().FindIndex(name => name.Equals("TTC", StringComparison.OrdinalIgnoreCase));
if (ttcIndex >= 0)
    session.SetPart(ttcIndex);

string selectedCell = string.Empty;
string latestCellInput = string.Empty;
string latestCellCursor = string.Empty;
session.CellAddressChanged += (_, address) => selectedCell = address;
session.CellFormulaChanged += (_, input) => latestCellInput = input;
session.CellCursorChanged += (_, cursor) =>
{
    if (!cursor.Equals("EMPTY", StringComparison.OrdinalIgnoreCase))
        latestCellCursor = cursor;
};

Console.Error.WriteLine("Rendering tile...");
byte[] tile = session.PaintTile(1200, 800, 0, 0, 18000, 12000);
int distinctSampleColors = tile
    .Chunk(4 * 256)
    .Select(chunk => Convert.ToHexString(SHA256.HashData(chunk)))
    .Distinct(StringComparer.Ordinal)
    .Count();
if (distinctSampleColors < 2)
    throw new InvalidOperationException("LibreOfficeKit returned a blank or uniform tile.");

Console.Error.WriteLine("Editing a cell through LibreOfficeKit callbacks...");
session.PostMouse(0, 3000, 900, 1, 1, 0);
session.PostMouse(1, 3000, 900, 1, 1, 0);
for (int attempt = 0; attempt < 20 &&
     (string.IsNullOrEmpty(selectedCell) || string.IsNullOrEmpty(latestCellCursor)); attempt++)
    await Task.Delay(50);
if (string.IsNullOrEmpty(selectedCell))
    throw new InvalidOperationException("LibreOfficeKit did not report the selected cell address.");
if (!CursorContains(latestCellCursor, 3000, 900))
{
    throw new InvalidOperationException(
        $"LibreOfficeKit cursor '{latestCellCursor}' does not contain the click point 3000,900.");
}
CellStyleSnapshot sourceStyle = ReadCellStyle(workbookCopy, "TTC", selectedCell);
string editedCell = selectedCell;
string beforeFormatTileHash = Convert.ToHexString(SHA256.HashData(
    session.PaintTile(1200, 800, 0, 0, 18000, 12000)));

Console.Error.WriteLine("Applying Home-style cell formatting...");
if (formatMode is "all" or "font")
{
    session.QueueCurrentCellFormat(fontName: "Courier New");
    session.PostUnoCommand(
        ".uno:CharFontName",
        UnoArgument("CharFontName.FamilyName", "string", "Courier New"));
}
if (formatMode is "all" or "size")
{
    session.QueueCurrentCellFormat(fontSize: 14);
    session.PostUnoCommand(
        ".uno:FontHeight",
        UnoArguments(
            ("FontHeight.Height", "float", "14"),
            ("FontHeight.Prop", "short", "100"),
            ("FontHeight.Diff", "float", "0")));
}
if (formatMode is "all" or "color")
{
    session.QueueCurrentCellFormat(fontColor: "#1565C0");
    session.PostUnoCommand(
        ".uno:Color",
        UnoArgument("Color", "long", Convert.ToInt32("1565C0", 16).ToString()));
}
if (formatMode is "all" or "fill")
{
    session.QueueCurrentCellFormat(fillColor: "#FFF2CC");
    session.PostUnoCommand(
        ".uno:BackgroundColor",
        UnoArgument("BackgroundColor", "long", Convert.ToInt32("FFF2CC", 16).ToString()));
}
if (formatMode is "boldkey" or "bold")
{
    session.QueueCurrentCellFormat(toggleBold: true);
    session.PostShortcutKey(0x2000 | 513);
}
if (formatMode is "all" or "align")
{
    session.QueueCurrentCellFormat(horizontalAlignment: "center");
    session.PostUnoCommand(".uno:CommonAlignHorizontalCenter");
}
if (formatMode is "all" or "wrap")
{
    session.QueueCurrentCellFormat(toggleWrapText: true);
    session.PostUnoCommand(".uno:WrapText");
}
await Task.Delay(750);
string afterFormatTileHash = Convert.ToHexString(SHA256.HashData(
    session.PaintTile(1200, 800, 0, 0, 18000, 12000)));

string directEditMarker = $"H2_LOK_EDIT_{DateTime.UtcNow:HHmmss}";
session.PostText(directEditMarker);
session.PostKey(13);
for (int attempt = 0; attempt < 20 && !latestCellInput.Contains(directEditMarker, StringComparison.Ordinal); attempt++)
    await Task.Delay(50);
if (!latestCellInput.Contains(directEditMarker, StringComparison.Ordinal))
    throw new InvalidOperationException("LibreOfficeKit did not report the edited cell value.");

string formulaBarMarker = $"H2_FX_{DateTime.UtcNow:HHmmss}_Ti\u1EBFng_Vi\u1EC7t";
session.ReplaceCurrentCellInput(formulaBarMarker);
for (int attempt = 0; attempt < 20 && !latestCellInput.Contains(formulaBarMarker, StringComparison.Ordinal); attempt++)
    await Task.Delay(50);
if (!latestCellInput.Contains(formulaBarMarker, StringComparison.Ordinal))
    throw new InvalidOperationException("LibreOfficeKit did not report the formula-bar replacement value.");

Console.Error.WriteLine("Saving workbook...");
await session.SaveAsync();
WorkbookTableData savedTable = new OpenXmlWorkbookReader().ReadTable(workbookCopy, "TTC");
string persistedCellValue = ReadCell(savedTable, editedCell);
if (!persistedCellValue.Equals(formulaBarMarker, StringComparison.Ordinal))
{
    throw new InvalidOperationException(
        $"Edited value was not persisted to TTC!{editedCell}; read back '{persistedCellValue}'.");
}
int savedFormulaCount = CountFormulas(workbookCopy);
if (savedFormulaCount != sourceFormulaCount)
    throw new InvalidOperationException(
        $"Formula count changed after LibreOfficeKit save: {sourceFormulaCount} -> {savedFormulaCount}.");
CellStyleSnapshot savedStyle = ReadCellStyle(workbookCopy, "TTC", editedCell);
if (formatMode == "all" &&
    (!savedStyle.FontName.Equals("Courier New", StringComparison.OrdinalIgnoreCase) ||
    Math.Abs(savedStyle.FontSize - 14) > 0.01 ||
    !savedStyle.FontColor.Contains("FF1565C0", StringComparison.OrdinalIgnoreCase) ||
    !savedStyle.FillColor.Contains("FFFFF2CC", StringComparison.OrdinalIgnoreCase) ||
    !savedStyle.HorizontalAlignment.Equals("center", StringComparison.OrdinalIgnoreCase) ||
    !savedStyle.WrapText))
{
    throw new InvalidOperationException(
        $"Home formatting was not persisted as expected: {JsonSerializer.Serialize(savedStyle)}");
}
Console.Error.WriteLine("Exporting workbook copy...");
if (!session.SaveCopy(exportedCopy))
    throw new IOException("LibreOfficeKit could not export the verification workbook.");

var report = new
{
    processId = Environment.ProcessId,
    runtime = runtime.NativeLibraryPath,
    workbook = workbookCopy,
    sheets,
    activeSheet = sheets.Count == 0 ? string.Empty : sheets[session.CurrentPart],
    tileBytes = tile.Length,
    distinctSampleColors,
    tileSha256 = Convert.ToHexString(SHA256.HashData(tile)),
    selectedCell,
    latestCellCursor,
    editedCell,
    directEditMarker,
    formulaBarMarker,
    latestCellInput,
    persistedCellValue,
    sourceFormulaCount,
    savedFormulaCount,
    beforeFormatTileHash,
    afterFormatTileHash,
    sourceStyle,
    savedStyle,
    exportedCopy,
    exportedBytes = new FileInfo(exportedCopy).Length
};
Console.WriteLine(JsonSerializer.Serialize(report, new JsonSerializerOptions { WriteIndented = true }));
return 0;

static string UnoArgument(string name, string type, string value)
    => UnoArguments((name, type, value));

static string UnoArguments(params (string Name, string Type, string Value)[] arguments)
    => JsonSerializer.Serialize(arguments.ToDictionary(
        argument => argument.Name,
        argument => (object)new Dictionary<string, string>
        {
            ["type"] = argument.Type,
            ["value"] = argument.Value
        }));

static int CountFormulas(string path)
{
    using SpreadsheetDocument document = SpreadsheetDocument.Open(path, false);
    WorkbookPart? workbookPart = document.WorkbookPart;
    return workbookPart == null
        ? 0
        : workbookPart.WorksheetParts.Sum(part =>
            (part.Worksheet ?? throw new InvalidDataException("Worksheet is missing."))
            .Descendants<S.Cell>().Count(cell => cell.CellFormula != null));
}

static CellStyleSnapshot ReadCellStyle(string path, string sheetName, string cellReference)
{
    using SpreadsheetDocument document = SpreadsheetDocument.Open(path, false);
    WorkbookPart workbookPart = document.WorkbookPart
        ?? throw new InvalidDataException("Workbook part is missing.");
    S.Workbook workbook = workbookPart.Workbook
        ?? throw new InvalidDataException("Workbook is missing.");
    S.Sheet sheet = workbook.Descendants<S.Sheet>().First(item =>
        string.Equals(item.Name?.Value, sheetName, StringComparison.OrdinalIgnoreCase));
    WorksheetPart worksheetPart = (WorksheetPart)workbookPart.GetPartById(sheet.Id!);
    S.Worksheet worksheet = worksheetPart.Worksheet
        ?? throw new InvalidDataException("Worksheet is missing.");
    S.Cell cell = worksheet.Descendants<S.Cell>().First(item =>
        string.Equals(item.CellReference?.Value, cellReference, StringComparison.OrdinalIgnoreCase));
    S.Stylesheet styles = workbookPart.WorkbookStylesPart?.Stylesheet
        ?? throw new InvalidDataException("Workbook stylesheet is missing.");
    S.CellFormat format = styles.CellFormats!.Elements<S.CellFormat>()
        .ElementAt((int)(cell.StyleIndex?.Value ?? 0));
    S.Font font = styles.Fonts!.Elements<S.Font>()
        .ElementAt((int)(format.FontId?.Value ?? 0));
    S.Fill fill = styles.Fills!.Elements<S.Fill>()
        .ElementAt((int)(format.FillId?.Value ?? 0));
    S.PatternFill? pattern = fill.GetFirstChild<S.PatternFill>();

    return new CellStyleSnapshot(
        font.FontName?.Val?.Value ?? string.Empty,
        font.FontSize?.Val?.Value ?? 0,
        font.Bold != null,
        font.Color?.OuterXml ?? string.Empty,
        pattern?.ForegroundColor?.OuterXml ?? string.Empty,
        format.Alignment?.Horizontal?.InnerText ?? string.Empty,
        format.Alignment?.WrapText?.Value ?? false,
        format.Alignment?.OuterXml ?? string.Empty,
        fill.OuterXml);
}

static string ReadCell(WorkbookTableData table, string reference)
{
    int separator = 0;
    while (separator < reference.Length && char.IsLetter(reference[separator]))
        separator++;
    int column = 0;
    foreach (char character in reference[..separator])
        column = column * 26 + (char.ToUpperInvariant(character) - 'A' + 1);
    int row = int.Parse(reference[separator..]);
    int columnIndex = column - 1;
    if (row == 1)
        return columnIndex < table.Headers.Count ? table.Headers[columnIndex] : string.Empty;

    int rowIndex = row - 2;
    return rowIndex >= 0 && rowIndex < table.Rows.Count && columnIndex < table.Rows[rowIndex].Count
        ? table.Rows[rowIndex][columnIndex]
        : string.Empty;
}

static bool CursorContains(string payload, int x, int y)
{
    string[] values = payload.Split(',', StringSplitOptions.TrimEntries);
    return values.Length >= 4 &&
           int.TryParse(values[0], out int left) &&
           int.TryParse(values[1], out int top) &&
           int.TryParse(values[2], out int width) &&
           int.TryParse(values[3], out int height) &&
           x >= left && x <= left + width &&
           y >= top && y <= top + height;
}

internal sealed record CellStyleSnapshot(
    string FontName,
    double FontSize,
    bool Bold,
    string FontColor,
    string FillColor,
    string HorizontalAlignment,
    bool WrapText,
    string AlignmentXml,
    string FillXml);
