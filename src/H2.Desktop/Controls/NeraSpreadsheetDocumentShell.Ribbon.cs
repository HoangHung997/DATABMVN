using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Threading.Tasks;
using Avalonia;
using Avalonia.Controls;
using Avalonia.Layout;
using Avalonia.Media;
using NeraSpreadSheet.Avalonia;
using NeraSpreadSheet.Commands;
using NeraSpreadSheet.Core;
using NeraSpreadSheet.Editing;
using NeraSpreadSheet.Foundation;
using NeraSpreadSheet.Iconography;
using NeraSpreadSheet.Rendering.Spreadsheet;
using NeraSpreadSheet.Ribbon.Core;

namespace H2.Desktop.Controls;

public sealed partial class NeraSpreadsheetDocumentShell
{
    private CommandRegistry? _ribbonCommands;
    private IReadOnlyList<SpreadsheetTableStyleGalleryItem>? _gallerySource;
    private readonly Dictionary<string, RibbonGalleryPreview> _galleryThumbnails =
        new(StringComparer.Ordinal);
    private bool _showGridlines = true;

    private CommandRegistry CreateFullRibbonCommandRegistry(SpreadsheetSession session)
    {
        var registry = new CommandRegistry();
        var captions = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
        {
            ["Edit.Undo"] = "Hoàn tác",
            ["Edit.Redo"] = "Làm lại",
            ["Edit.Copy"] = "Sao chép",
            ["Edit.Cut"] = "Cắt",
            ["Edit.Paste"] = "Dán",
            ["Cell.ClearContents"] = "Xóa nội dung",
            ["Cell.Format.Bold"] = "Đậm",
            ["Cell.Format.Italic"] = "Nghiêng",
            ["Cell.Merge"] = "Gộp ô",
            ["Cell.Unmerge"] = "Tách ô",
            ["Formula.RecalculateWorkbook"] = "Tính lại workbook",
            ["Data.SortAscending"] = "Sắp xếp tăng",
            ["Data.SortDescending"] = "Sắp xếp giảm",
            ["Structure.Row.Insert"] = "Chèn hàng",
            ["Structure.Row.Delete"] = "Xóa hàng",
            ["Structure.Row.Hide"] = "Ẩn hàng",
            ["Structure.Row.Unhide"] = "Hiện hàng",
            ["Structure.Column.Insert"] = "Chèn cột",
            ["Structure.Column.Delete"] = "Xóa cột",
            ["Structure.Column.Hide"] = "Ẩn cột",
            ["Structure.Column.Unhide"] = "Hiện cột",
            ["View.FreezePanes"] = "Cố định khung",
            ["View.UnfreezePanes"] = "Bỏ cố định",
            ["View.Split.Undo"] = "Hoàn tác chia khung",
            ["View.Split.Redo"] = "Làm lại chia khung",
            ["Insert.Chart.Column"] = "Biểu đồ cột",
            ["Insert.Chart.Bar"] = "Biểu đồ thanh",
            ["Insert.Chart.Line"] = "Biểu đồ đường",
            ["Insert.Chart.Pie"] = "Biểu đồ tròn",
            ["Insert.Pivot.Sum"] = "Bảng tổng hợp"
        };

        foreach (CommandId id in session.Commands.RegisteredCommandIds)
        {
            if (!session.Commands.TryResolve(id, out CommandDescriptor? source, out ICommandHandler? handler) ||
                source is null || handler is null)
            {
                throw new InvalidOperationException($"Missing Nera command {id}.");
            }

            string caption = captions.GetValueOrDefault(id.Value, source.Caption);
            string tooltip = captions.GetValueOrDefault(id.Value, source.Tooltip ?? source.Caption);
            registry.Register(
                new CommandDescriptor(id, caption, tooltip, source.IconKey, source.Shortcut)
                {
                    CaptionResourceKey = caption,
                    TooltipResourceKey = tooltip
                },
                handler);
        }

        AddRibbonCommand(registry, "Document.Save", "Lưu DLDA", "file.save", _ =>
            SaveRequested?.Invoke(this, EventArgs.Empty));
        AddRibbonCommand(registry, "Host.Font", "Phông chữ", "font.family", value =>
                ApplyStyle(style => style with { Font = style.Font with { Family = value! } }),
            () => ChoiceState(session.Styles.ActiveCellStyle.Font.Family,
                "Segoe UI", "Arial", "Calibri", "Times New Roman"));
        AddRibbonCommand(registry, "Host.FontSize", "Cỡ chữ", "font.size", value =>
                ApplyStyle(style => style with { Font = style.Font with { Size = ParseNumber(value!) } }),
            () => ChoiceState(session.Styles.ActiveCellStyle.Font.Size.ToString(CultureInfo.InvariantCulture),
                "10", "11", "12", "14", "16", "18", "24"));
        AddRibbonCommand(registry, "Host.Underline", "Gạch chân", "font.underline", _ =>
                ApplyStyle(style => style with
                {
                    Font = style.Font with { Underline = !style.Font.Underline }
                }),
            () => new CommandState(true, session.Styles.ActiveCellStyle.Font.Underline));
        AddRibbonCommand(registry, "Host.Fill", "Màu nền", "fill.color", value =>
            {
                ColorRgba color = ParseColor(value!);
                if (color.Alpha == 0)
                    session.Styles.ClearFill();
                else
                    session.Styles.SetFill(color);
            },
            () => ColorState(session.Styles.ActiveCellStyle.Fill.IsVisible
                ? session.Styles.ActiveCellStyle.Fill.Color
                : new ColorRgba(0, 0, 0, 0)));
        AddRibbonCommand(registry, "Host.FontColor", "Màu chữ", "font.color", value =>
                session.Styles.SetFontColor(ParseColor(value!)),
            () => ColorState(session.Styles.ActiveCellStyle.Font.Color));

        foreach (CellHorizontalAlignment alignment in new[]
                 {
                     CellHorizontalAlignment.Left,
                     CellHorizontalAlignment.Center,
                     CellHorizontalAlignment.Right
                 })
        {
            string caption = alignment switch
            {
                CellHorizontalAlignment.Left => "Căn trái",
                CellHorizontalAlignment.Center => "Căn giữa",
                _ => "Căn phải"
            };
            AddRibbonCommand(registry, $"Host.Align.{alignment}", caption,
                $"align.{alignment.ToString().ToLowerInvariant()}", _ =>
                    ApplyStyle(style => style with
                    {
                        Alignment = style.Alignment with { Horizontal = alignment }
                    }),
                () => new CommandState(true,
                    session.Styles.ActiveCellStyle.Alignment.Horizontal == alignment));
        }

        AddRibbonCommand(registry, "Host.Wrap", "Ngắt dòng", "align.wrap", _ =>
                ApplyStyle(style => style with
                {
                    Alignment = style.Alignment with
                    {
                        WrapText = !style.Alignment.WrapText
                    }
                }),
            () => new CommandState(true, session.Styles.ActiveCellStyle.Alignment.WrapText));
        AddRibbonCommand(registry, "Host.Number", "Định dạng số", "number.format", value =>
                session.Styles.SetNumberFormat(value!),
            () => new CommandState(true, null, null,
                session.Styles.ActiveCellStyle.NumberFormat.FormatCode,
                [
                    new CommandItem("General", "Chung"),
                    new CommandItem("#,##0", "Số nguyên"),
                    new CommandItem("#,##0.00", "Hai số thập phân"),
                    new CommandItem("0%", "Phần trăm"),
                    new CommandItem("dd/mm/yyyy", "Ngày tháng")
                ]));
        AddRibbonCommand(registry, "Host.Percent", "Phần trăm", "number.percent", _ =>
            session.Styles.SetNumberFormat("0%"));
        AddRibbonCommand(registry, "Host.Decimal", "Hai số thập phân", "number.decimal-increase", _ =>
            session.Styles.SetNumberFormat("#,##0.00"));
        AddRibbonCommand(registry, "Host.Borders", "Đường viền", "border.all", _ =>
            session.Styles.SetAllBorders(
                CellBorderLineStyle.Thin,
                new ColorRgba(105, 120, 132)));
        AddRibbonCommand(registry, "Host.Filter", "Mở bộ lọc", "data.filter", _ =>
            ShowFilterDialog());
        AddRibbonCommand(registry, "Host.FilterClear", "Xóa bộ lọc", "data.filter-clear", _ =>
                session.WorksheetFilter.ClearCriteria(),
            () => new CommandState(session.ActiveWorksheet.AutoFilter is not null));
        AddRibbonCommand(registry, "Host.FilterReapply", "Áp dụng lại", "data.filter-reapply", _ =>
            {
                if (session.TryResolveActiveAutoFilterTarget(out var target))
                    session.Sort.ReapplyAutoFilter(target);
            },
            () => new CommandState(session.TryResolveActiveAutoFilterTarget(out _)));
        AddRibbonCommand(registry, "Host.FormulaHelp", "Trợ giúp hàm", "formula.insert", _ =>
            ShowFormulaHelp());
        AddRibbonCommand(registry, "Host.FormulaSum", "Chèn hàm SUM", "formula.autosum", _ =>
            _spreadsheet.ActiveSpreadsheet.BeginEdit("=SUM("));
        AddRibbonCommand(registry, "Host.FormulaAverage", "Chèn AVERAGE", "formula.statistical", _ =>
            _spreadsheet.ActiveSpreadsheet.BeginEdit("=AVERAGE("));
        AddRibbonCommand(registry, "Host.FormulaIf", "Chèn hàm IF", "formula.logical", _ =>
            _spreadsheet.ActiveSpreadsheet.BeginEdit("=IF("));
        AddRibbonCommand(registry, "Host.FormulaLookup", "Chèn XLOOKUP", "formula.lookup", _ =>
            _spreadsheet.ActiveSpreadsheet.BeginEdit("=XLOOKUP("));
        AddRibbonCommand(registry, "Host.Orientation", "Hướng giấy", "page.orientation", value =>
                SetPageSetup(setup => setup with
                {
                    Orientation = value == "landscape"
                        ? SpreadsheetPageOrientation.Landscape
                        : SpreadsheetPageOrientation.Portrait
                }),
            () => new CommandState(true, null, null,
                session.ActiveWorksheet.GetPrintSettings().PageSetup.Orientation ==
                SpreadsheetPageOrientation.Landscape ? "landscape" : "portrait",
                [new CommandItem("portrait", "Dọc"), new CommandItem("landscape", "Ngang")]));
        AddRibbonCommand(registry, "Host.Paper", "Khổ giấy", "page.size", value =>
                SetPageSetup(setup => setup with
                {
                    PaperSize = value == "A3" ? SpreadsheetPaperSize.A3 : SpreadsheetPaperSize.A4
                }),
            () => ChoiceState(session.ActiveWorksheet.GetPrintSettings().PageSetup.PaperSize.Name,
                "A4", "A3"));
        AddRibbonCommand(registry, "Host.Margins", "Lề trang", "page.margins", value =>
                SetPageSetup(setup => setup with
                {
                    Margins = value == "narrow"
                        ? SpreadsheetPageMargins.Narrow
                        : SpreadsheetPageMargins.Normal
                }),
            () => new CommandState(true, null, null,
                session.ActiveWorksheet.GetPrintSettings().PageSetup.Margins ==
                SpreadsheetPageMargins.Narrow ? "narrow" : "normal",
                [new CommandItem("normal", "Bình thường"), new CommandItem("narrow", "Hẹp")]));
        AddRibbonCommand(registry, "Host.PrintGrid", "In đường lưới", "page.gridlines", _ =>
                SetPageSetup(setup => setup with { PrintGridlines = !setup.PrintGridlines }),
            () => new CommandState(true,
                session.ActiveWorksheet.GetPrintSettings().PageSetup.PrintGridlines));
        AddRibbonCommand(registry, "Host.PrintHeadings", "In tiêu đề", "page.headings", _ =>
                SetPageSetup(setup => setup with { PrintHeadings = !setup.PrintHeadings }),
            () => new CommandState(true,
                session.ActiveWorksheet.GetPrintSettings().PageSetup.PrintHeadings));
        AddRibbonCommand(registry, "Host.PrintPreview", "Xem trước in", "file.print", _ =>
            ShowPrintPreview());
        AddRibbonCommand(registry, "Host.Statistics", "Thống kê workbook", "review.statistics", _ =>
            ShowStatistics());
        AddRibbonCommand(registry, "Host.Errors", "Kiểm tra lỗi ô", "formula.error-check", _ =>
            ShowCellErrors());
        AddRibbonCommand(registry, "Host.Gridlines", "Đường lưới", "view.gridlines", _ =>
            {
                _showGridlines = !_showGridlines;
                ForEachPane(pane => pane.RenderTheme = pane.RenderTheme with
                {
                    GridLine = _showGridlines
                        ? ColorRgba.GridLine
                        : new ColorRgba(0, 0, 0, 0)
                });
            },
            () => new CommandState(true, _showGridlines));
        AddRibbonCommand(registry, "Host.Headers", "Tiêu đề hàng cột", "view.show", _ =>
            ForEachPane(pane => pane.RenderTheme = pane.RenderTheme with
            {
                ShowHeaders = !pane.RenderTheme.ShowHeaders
            }),
            () => new CommandState(true, _spreadsheet.ActiveSpreadsheet.RenderTheme.ShowHeaders));
        AddRibbonCommand(registry, "Host.Zoom", "Thu phóng", "view.zoom", value =>
                _spreadsheet.SetZoom(ParseNumber(value!) / 100),
            () => ChoiceState(
                (_spreadsheet.ActiveSpreadsheet.Zoom * 100).ToString(CultureInfo.InvariantCulture),
                "75", "100", "125", "150", "200"));
        AddRibbonCommand(registry, "Host.ZoomReset", "100%", "view.zoom-100", _ =>
            _spreadsheet.SetZoom(1));

        _ribbonCommands = registry;
        return registry;
    }

    private RibbonDefinition CreateHomeRibbonDefinition() => LocalizeDefinition(new RibbonDefinition(
    [
        new RibbonTabDefinition("home", "Trang đầu",
        [
            Group("clipboard", "Bảng tạm", 100,
                Large("Edit.Paste"), Item("Edit.Cut"), Item("Edit.Copy"), Item("Cell.ClearContents")),
            Group("font", "Phông chữ", 90,
                Choice("Host.Font", 122), Choice("Host.FontSize", 64), Item("Host.Borders"),
                Toggle("Cell.Format.Bold"), Toggle("Cell.Format.Italic"), Toggle("Host.Underline"),
                ColorItem("Host.Fill"), ColorItem("Host.FontColor")),
            Group("alignment", "Căn chỉnh", 80,
                Toggle("Host.Align.Left"), Toggle("Host.Align.Center"), Toggle("Host.Align.Right"),
                Toggle("Host.Wrap"), Item("Cell.Merge"), Item("Cell.Unmerge")),
            Group("number", "Số", 60,
                Choice("Host.Number", 130), Item("Host.Percent"), Item("Host.Decimal")),
            Group("cells", "Ô", 30,
                Item("Structure.Row.Insert"), Item("Structure.Row.Delete"), Item("Structure.Row.Hide"),
                Item("Structure.Column.Insert"), Item("Structure.Column.Delete"), Item("Structure.Column.Hide")),
            Group("editing", "Chỉnh sửa", 20,
                Item("Edit.Undo"), Item("Edit.Redo"), Item("Host.Filter"))
        ])
    ],
    [],
    [new RibbonCommandSurfaceItem("Document.Save", "1")],
    []));

    private static RibbonDefinition LocalizeDefinition(RibbonDefinition definition) => new(
        definition.Tabs.Select(tab => new RibbonTabDefinition(
            tab.Id,
            tab.Caption,
            tab.Groups.Select(group => new RibbonGroupDefinition(
                group.Id,
                group.Caption,
                group.Items,
                group.Order,
                group.CollapsePriority)
            {
                CaptionResourceKey = group.Caption
            }),
            tab.Order)
        {
            CaptionResourceKey = tab.Caption
        }),
        definition.ContextualTabs,
        definition.QuickAccessToolbar,
        definition.Backstage);

    private static RibbonGroupDefinition Group(
        string id,
        string caption,
        int priority,
        params RibbonItemDefinition[] items) =>
        new(id, caption, items, 0, priority);

    private static RibbonItemDefinition Item(string id) => new(id);

    private static RibbonItemDefinition Large(string id) => new(id, IsLarge: true);

    private static RibbonItemDefinition Toggle(string id) =>
        new(id, RibbonItemKind.Toggle);

    private static RibbonItemDefinition Choice(string id, double width) =>
        new(id, RibbonItemKind.ComboBox, measurement: _ => width);

    private static RibbonItemDefinition ColorItem(string id) =>
        new(id, RibbonItemKind.ColorPicker,
            measurement: context => Math.Max(122d, context.DefaultWidth));

    private void AddRibbonCommand(
        CommandRegistry registry,
        string id,
        string caption,
        string icon,
        Action<string?> execute,
        Func<CommandState>? state = null) =>
        registry.Register(
            new CommandDescriptor(id, caption, caption, icon)
            {
                CaptionResourceKey = caption,
                TooltipResourceKey = caption
            },
            new HostRibbonHandler(execute, state));

    private void ApplyStyle(Func<CellStyle, CellStyle> transform) =>
        _session?.Styles.ApplyToSelection(transform, "Định dạng từ Ribbon");

    private static CommandState ChoiceState(string selected, params string[] values) =>
        new(true, null, null, selected,
            values.Select(value => new CommandItem(value, value)));

    private static CommandState ColorState(ColorRgba selected) =>
        new(true, null, null,
            selected.Alpha == 0
                ? "#00000000"
                : $"#{selected.Red:X2}{selected.Green:X2}{selected.Blue:X2}",
            [
                new CommandItem("#00000000", "Không màu"),
                new CommandItem("#217346", "Xanh lá"),
                new CommandItem("#156082", "Xanh lam"),
                new CommandItem("#FFC000", "Vàng"),
                new CommandItem("#C00000", "Đỏ"),
                new CommandItem("#FFFFFF", "Trắng"),
                new CommandItem("#000000", "Đen")
            ]);

    private RibbonGalleryPreview? CreateTableStylePreview(CommandItem choice)
    {
        if (_session is null)
            return null;

        IReadOnlyList<SpreadsheetTableStyleGalleryItem> source =
            _session.TableDesign.Refresh().Styles;
        if (!ReferenceEquals(source, _gallerySource))
        {
            _gallerySource = source;
            _galleryThumbnails.Clear();
        }

        if (_galleryThumbnails.TryGetValue(choice.Value, out RibbonGalleryPreview? cached))
            return cached;

        IReadOnlyList<TableStylePreviewCell>? cells = source
            .FirstOrDefault(entry => entry.Name == choice.Value)?.Preview;
        if (cells is null || cells.Count == 0)
            return null;

        var preview = new RibbonGalleryPreview(
            cells.Max(cell => cell.RowIndex) + 1,
            cells.Max(cell => cell.ColumnIndex) + 1,
            cells.Select(cell => new RibbonGalleryPreviewCell(
                Argb(cell.Style.Fill.IsVisible ? cell.Style.Fill.Color : ColorRgba.White),
                Argb(cell.Style.Font.Color))));
        _galleryThumbnails.Add(choice.Value, preview);
        return preview;
    }

    private void RefreshRibbonRuntime()
    {
        if (_session is null || _ribbonRuntime is null)
            return;

        SpreadsheetTableDesignSnapshot table = _session.TableDesign.Refresh();
        var context = new RibbonSelectionContext(table.HasSelection, table.IsInTable);
        if (_ribbonRuntime.SelectionContext != context)
            _ribbonRuntime.SetSelectionContext(context);
        else
            _ribbonRuntime.Refresh();
    }

    private void ShowFilterDialog()
    {
        if (_session is null)
            return;

        var input = new TextBox
        {
            PlaceholderText = "Nhập nội dung cần lọc",
            MinWidth = 300,
            Margin = new Thickness(0, 8)
        };
        var apply = new Button { Content = "Áp dụng", Padding = new Thickness(12, 4) };
        var clear = new Button { Content = "Xóa lọc", Padding = new Thickness(12, 4) };
        var buttons = new StackPanel
        {
            Orientation = Orientation.Horizontal,
            Spacing = 6,
            HorizontalAlignment = HorizontalAlignment.Right
        };
        buttons.Children.Add(clear);
        buttons.Children.Add(apply);
        var panel = new StackPanel { Margin = new Thickness(18), Spacing = 6 };
        panel.Children.Add(new TextBlock
        {
            Text = $"Lọc cột {_session.Selection.ActiveCell.ColumnIndex + 1}",
            FontWeight = FontWeight.SemiBold
        });
        panel.Children.Add(input);
        panel.Children.Add(buttons);
        var window = CreateOwnedWindow("Bộ lọc", 390, 170, panel);
        apply.Click += (_, _) =>
        {
            ApplyActiveColumnFilter(input.Text);
            window.Close();
        };
        clear.Click += (_, _) =>
        {
            _session.WorksheetFilter.ClearCriteria();
            window.Close();
        };
        ShowOwnedWindow(window);
        input.Focus();
    }

    private void ApplyActiveColumnFilter(string? text)
    {
        if (_session is null)
            return;

        string query = text?.Trim() ?? string.Empty;
        if (query.Length == 0)
        {
            _session.WorksheetFilter.ClearCriteria();
            return;
        }

        Worksheet worksheet = _session.ActiveWorksheet;
        KeyValuePair<CellAddress, CellData>[] used = worksheet.EnumerateUsedCells().ToArray();
        int lastRow = used.Select(pair => pair.Key.RowIndex).DefaultIfEmpty(0).Max();
        int lastColumn = used.Select(pair => pair.Key.ColumnIndex).DefaultIfEmpty(0).Max();
        int column = Math.Clamp(_session.Selection.ActiveCell.ColumnIndex, 0, lastColumn);
        _session.WorksheetFilter.SetRange(new CellRange(default, new CellAddress(lastRow, lastColumn)));
        _session.WorksheetFilter.ApplyCustomFilter(
            column,
            new TableFilterCondition(
                TableFilterComparisonOperator.Contains,
                CellValue.FromText(query)));
    }

    private void ShowFormulaHelp()
    {
        if (_session is null)
            return;

        var help = _session.FormulaEditing.GetFunctionHelp("=SUM(", 5)?.Function;
        ShowMessage(
            "Trợ giúp công thức",
            help is null
                ? "Nhập dấu = trong ô để mở gợi ý hàm và đối số."
                : $"{help.Signature}\n\n{help.Description}\n\n" +
                  string.Join(Environment.NewLine,
                      help.Arguments.Select(argument =>
                          $"{argument.Name}: {argument.Description}")));
    }

    private void ShowStatistics()
    {
        if (_session is null)
            return;
        ShowMessage(
            "Thống kê workbook",
            $"Trang tính: {_session.Workbook.Worksheets.Count}\n" +
            $"Ô có dữ liệu: {_session.ActiveWorksheet.EnumerateUsedCells().Count()}\n" +
            $"Bảng: {_session.ActiveWorksheet.Tables.Count}");
    }

    private void ShowCellErrors()
    {
        if (_session is null)
            return;
        string errors = string.Join(
            Environment.NewLine,
            _session.ActiveWorksheet.EnumerateUsedCells()
                .Where(pair => pair.Value.Value.Kind == CellValueKind.Error)
                .Take(100)
                .Select(pair => $"{pair.Key}: {pair.Value.Value}"));
        ShowMessage("Kiểm tra lỗi ô",
            errors.Length == 0 ? "Không có ô lỗi trong trang tính." : errors);
    }

    private void SetPageSetup(Func<SpreadsheetPageSetup, SpreadsheetPageSetup> change)
    {
        if (_session is null)
            return;
        Worksheet worksheet = _session.ActiveWorksheet;
        WorksheetPrintSettings before = worksheet.GetPrintSettings();
        WorksheetPrintSettings after = before with { PageSetup = change(before.PageSetup) };
        _session.Execute(new PrintSettingsOperation(worksheet, before, after));
    }

    private void ShowPrintPreview()
    {
        if (_session is null)
            return;
        Worksheet worksheet = _session.ActiveWorksheet;
        WorksheetSnapshot snapshot = WorksheetSnapshot.Capture(worksheet);
        WorksheetPrintSettings settings = worksheet.GetPrintSettings();
        KeyValuePair<CellAddress, CellData>[] used = worksheet.EnumerateUsedCells().ToArray();
        var usedRange = new CellRange(
            default,
            new CellAddress(
                used.Select(pair => pair.Key.RowIndex).DefaultIfEmpty(0).Max(),
                used.Select(pair => pair.Key.ColumnIndex).DefaultIfEmpty(0).Max()));
        var plan = SpreadsheetPageLayoutPlanner.CreatePlan(
            snapshot,
            settings.PrintArea ?? usedRange,
            settings.PageSetup);
        var preview = new NeraPrintPreviewControl
        {
            Session = new SpreadsheetPrintPreviewSession(
                snapshot,
                plan,
                _session.Workbook.Styles)
        };
        var window = CreateOwnedWindow("Xem trước in", 900, 700, preview);
        window.Closed += (_, _) => preview.Dispose();
        ShowOwnedWindow(window);
    }

    private void ShowMessage(string title, string message)
    {
        var close = new Button
        {
            Content = "Đóng",
            HorizontalAlignment = HorizontalAlignment.Right,
            Padding = new Thickness(12, 4)
        };
        var panel = new StackPanel { Margin = new Thickness(18), Spacing = 14 };
        panel.Children.Add(new TextBlock
        {
            Text = message,
            TextWrapping = TextWrapping.Wrap,
            MaxWidth = 620
        });
        panel.Children.Add(close);
        var window = CreateOwnedWindow(title, 680, 420, panel);
        close.Click += (_, _) => window.Close();
        ShowOwnedWindow(window);
    }

    private Window CreateOwnedWindow(string title, double width, double height, Control content)
    {
        var window = new Window
        {
            Title = title,
            Width = width,
            Height = height,
            MinWidth = Math.Min(width, 420),
            MinHeight = Math.Min(height, 160),
            Content = content,
            WindowStartupLocation = WindowStartupLocation.CenterOwner
        };
        _dialogs.Add(window);
        window.Closed += (_, _) => _dialogs.Remove(window);
        return window;
    }

    private void ShowOwnedWindow(Window window)
    {
        if (TopLevel.GetTopLevel(this) is Window owner)
            window.Show(owner);
        else
            window.Show();
    }

    private void ForEachPane(Action<NeraSpreadsheetControl> action)
    {
        foreach (SpreadsheetSplitViewPane pane in Enum.GetValues<SpreadsheetSplitViewPane>())
        {
            NeraSpreadsheetControl spreadsheet = _spreadsheet.GetPane(pane);
            action(spreadsheet);
            spreadsheet.InvalidateVisual();
        }
    }

    private static double ParseNumber(string value) =>
        double.Parse(value, CultureInfo.InvariantCulture);

    private static ColorRgba ParseColor(string text)
    {
        Color color = Color.Parse(text);
        return new ColorRgba(color.R, color.G, color.B, color.A);
    }

    private static uint Argb(ColorRgba color) =>
        ((uint)color.Alpha << 24) |
        ((uint)color.Red << 16) |
        ((uint)color.Green << 8) |
        color.Blue;

    private sealed class HostRibbonHandler(
        Action<string?> execute,
        Func<CommandState>? state) : IStatefulCommandHandler
    {
        public bool CanExecute(CommandContext context) => GetState(context).IsEnabled;

        public CommandState GetState(CommandContext context) =>
            state?.Invoke() ?? CommandState.Enabled;

        public ValueTask ExecuteAsync(CommandContext context)
        {
            context.CancellationToken.ThrowIfCancellationRequested();
            execute((context.Parameter as RibbonItemActivation)?.SelectedValue);
            return ValueTask.CompletedTask;
        }
    }

    private sealed class PrintSettingsOperation(
        Worksheet worksheet,
        WorksheetPrintSettings before,
        WorksheetPrintSettings after) : ISpreadsheetEditOperation
    {
        public Worksheet Worksheet => worksheet;

        public CellRange AffectedRange => new(default, default);

        public string Description => "Thiết lập trang in";

        public bool AffectsCalculation => false;

        public void Execute() => worksheet.SetPrintSettings(after);

        public void Undo() => worksheet.SetPrintSettings(before);
    }
}
