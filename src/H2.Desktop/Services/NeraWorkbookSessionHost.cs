using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using NeraSpreadSheet.Core;
using NeraSpreadSheet.Editing;
using NeraSpreadSheet.OpenXml;

namespace H2.Desktop.Services;

public sealed record NeraCellRangeChanged(
    Worksheet Worksheet,
    CellRange Range);

public sealed record NeraDimensionChanged(
    Worksheet Worksheet,
    DimensionChangedEventArgs Change);

/// <summary>
/// Owns the single Nera workbook session used by the Document tab. The host
/// loads from bytes already read by H2, so sheet and tab changes never touch
/// the source file or a NAS path.
/// </summary>
public sealed class NeraWorkbookSessionHost : IDisposable
{
    private readonly NeraOpenXmlSpreadsheetSessionSerializer _serializer = new();
    private readonly Dictionary<Worksheet, EventHandler<DimensionChangedEventArgs>> _dimensionHandlers = [];
    private readonly Dictionary<Worksheet, WorksheetAutoFilter?> _sourceFilters = [];
    private bool _activatingWorksheet;

    public SpreadsheetSession? Session { get; private set; }

    public event EventHandler<NeraCellRangeChanged>? CellsChanged;

    public event EventHandler<NeraDimensionChanged>? DimensionsChanged;

    public event EventHandler<SpreadsheetViewChangedEventArgs>? ViewChanged;

    public event EventHandler? SessionChanged;

    public SpreadsheetSession Load(byte[] workbookBytes)
    {
        ArgumentNullException.ThrowIfNull(workbookBytes);
        Clear();

        using var stream = new MemoryStream(workbookBytes, writable: false);
        SpreadsheetSession session = _serializer.LoadSessionAsync(
                stream,
                new OpenXmlImportOptions
                {
                    PreserveUnknownParts = true,
                    LoadCachedFormulaValues = true
                })
            .GetAwaiter()
            .GetResult();

        Session = session;
        foreach (Worksheet worksheet in session.Workbook.Worksheets)
        {
            worksheet.CellsChanged += Worksheet_CellsChanged;
            EventHandler<DimensionChangedEventArgs> handler = (_, args) =>
                DimensionsChanged?.Invoke(this, new NeraDimensionChanged(worksheet, args));
            _dimensionHandlers.Add(worksheet, handler);
            worksheet.Dimensions.Changed += handler;
        }

        session.View.Changed += SessionView_Changed;
        SessionChanged?.Invoke(this, EventArgs.Empty);
        return session;
    }

    public bool ActivateWorksheet(string? sheetName)
    {
        if (Session is null || string.IsNullOrWhiteSpace(sheetName))
            return false;

        Worksheet? worksheet = Session.Workbook.Worksheets.FirstOrDefault(candidate =>
            candidate.Name.Equals(sheetName, StringComparison.OrdinalIgnoreCase));
        if (worksheet is null || ReferenceEquals(worksheet, Session.ActiveWorksheet))
            return worksheet is not null;

        _activatingWorksheet = true;
        try
        {
            Session.ActivateWorksheet(worksheet);
        }
        finally
        {
            _activatingWorksheet = false;
        }

        return true;
    }

    public bool SetInput(string sheetName, CellAddress address, string input)
    {
        if (!ActivateWorksheet(sheetName) || Session is null)
            return false;

        string text = input ?? string.Empty;
        if (text.StartsWith('=') && text.Length > 1)
            Session.SetFormula(address, text);
        else
            Session.SetValue(address, ParseLiteral(text));
        return true;
    }

    public void SetColumnBFilter(string? filterText)
    {
        if (Session is null)
            return;

        Worksheet worksheet = Session.ActiveWorksheet;
        if (!_sourceFilters.ContainsKey(worksheet))
            _sourceFilters[worksheet] = worksheet.AutoFilter;

        string text = filterText?.Trim() ?? string.Empty;
        if (text.Length == 0)
        {
            Session.WorksheetFilter.SetAutoFilter(
                _sourceFilters[worksheet],
                "Restore source worksheet filter");
            return;
        }

        KeyValuePair<CellAddress, CellData>[] used = worksheet.EnumerateUsedCells().ToArray();
        int lastRow = used.Select(pair => pair.Key.RowIndex).DefaultIfEmpty(0).Max();
        int lastColumn = Math.Max(1, used.Select(pair => pair.Key.ColumnIndex).DefaultIfEmpty(1).Max());
        var range = new CellRange(
            new CellAddress(0, 0),
            new CellAddress(lastRow, lastColumn));
        var condition = new TableFilterCondition(
            TableFilterComparisonOperator.Contains,
            CellValue.FromText(text));
        var column = new WorksheetAutoFilterColumn(
            columnOffset: 1,
            firstCondition: condition);
        Session.WorksheetFilter.SetAutoFilter(
            new WorksheetAutoFilter(range, [column], hasHeaderRow: true),
            "Filter rows by column B");
    }

    public void Clear()
    {
        if (Session is { } session)
        {
            session.View.Changed -= SessionView_Changed;
            foreach (Worksheet worksheet in session.Workbook.Worksheets)
            {
                worksheet.CellsChanged -= Worksheet_CellsChanged;
                if (_dimensionHandlers.Remove(worksheet, out EventHandler<DimensionChangedEventArgs>? handler))
                    worksheet.Dimensions.Changed -= handler;
            }
        }

        _dimensionHandlers.Clear();
        _sourceFilters.Clear();
        Session = null;
        SessionChanged?.Invoke(this, EventArgs.Empty);
    }

    public void Dispose() => Clear();

    private void Worksheet_CellsChanged(object? sender, CellsChangedEventArgs e)
    {
        if (sender is Worksheet worksheet)
            CellsChanged?.Invoke(this, new NeraCellRangeChanged(worksheet, e.Range));
    }

    private void SessionView_Changed(object? sender, SpreadsheetViewChangedEventArgs e)
    {
        if (!_activatingWorksheet)
            ViewChanged?.Invoke(this, e);
    }

    private static object? ParseLiteral(string text)
    {
        if (text.Length == 0)
            return null;
        if (text.StartsWith('\''))
            return text[1..];
        if (bool.TryParse(text, out bool boolean))
            return boolean;

        const NumberStyles styles = NumberStyles.Float | NumberStyles.AllowThousands;
        if (double.TryParse(text, styles, CultureInfo.CurrentCulture, out double local) &&
            double.IsFinite(local))
        {
            return local;
        }

        if (double.TryParse(text, styles, CultureInfo.InvariantCulture, out double invariant) &&
            double.IsFinite(invariant))
        {
            return invariant;
        }

        return text;
    }
}
