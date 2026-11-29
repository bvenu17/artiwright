using Artiwright.Engine.Common;
using System.Globalization;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using Artiwright.Engine.Charts;
using Google.Protobuf;
using Artiwright.Engine.Pptx.Read;
using Artiwright.Engine.Xlsx.Write;
using A = DocumentFormat.OpenXml.Drawing;
using M = Artiwright.Model.V1;
using S = DocumentFormat.OpenXml.Spreadsheet;
using Xdr = DocumentFormat.OpenXml.Drawing.Spreadsheet;

namespace Artiwright.Engine.Xlsx.Read;

/// <summary>
/// Reads an .xlsx (or .xltx) into the Artiwright workbook model: sheets, cells (values, formulas
/// with shared and array forms, styles), column widths and row heights, merges, panes, names,
/// tables, conditional formats, validation, notes, links, charts and images. Every sheet records
/// the part it came from, so edits can be saved back into the same package.
/// </summary>
public static class XlsxReader
{
    public static byte[] Read(byte[] file) =>
        new M.Document { SchemaVersion = 1, Workbook = ReadWorkbook(file) }.ToByteArray();

    public static M.Workbook ReadWorkbook(byte[] file)
    {
        using var stream = new MemoryStream(Packages.WithoutDanglingRelationships(file), writable: false);
        using var doc = Open(stream);
        return ReadWorkbook(doc);
    }

    internal static SpreadsheetDocument Open(Stream stream)
    {
        try
        {
            return SpreadsheetDocument.Open(stream, false, new OpenSettings { AutoSave = false });
        }
        catch (OpenXmlPackageException ex)
        {
            throw new ArgumentException($"This file is not an Excel workbook that can be opened: {ex.Message}", ex);
        }
        catch (InvalidDataException ex)
        {
            throw new ArgumentException("This file is not an Excel workbook (it is not a valid zip package).", ex);
        }
    }

    internal static M.Workbook ReadWorkbook(SpreadsheetDocument doc)
    {
        var workbookPart = doc.WorkbookPart ?? throw new ArgumentException("The file has no workbook part.");
        var workbook = workbookPart.Workbook ?? throw new ArgumentException("The workbook part is empty.");
        var theme = ThemeInfo.Read(workbookPart.ThemePart);
        var styles = new StyleReader(workbookPart.WorkbookStylesPart?.Stylesheet, theme);
        var strings = (workbookPart.SharedStringTablePart?.SharedStringTable?.Elements<S.SharedStringItem>() ?? [])
            .Select(i => i.Text?.Text ?? string.Concat(i.Descendants<S.Text>().Select(t => t.Text))).ToList();
        var images = new ImageCatalog();
        var result = new M.Workbook { Theme = theme.Model.Clone() };
        result.Styles.AddRange(styles.CellStyles);

        var sheetEntries = workbook.Sheets?.Elements<S.Sheet>().ToList() ?? [];
        // Workbook names, for the hidden "_xlchart.v1.N" names Office 2016 charts read their cells through.
        var names = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        foreach (var dn in workbook.DefinedNames?.Elements<S.DefinedName>() ?? [])
        {
            if (dn.Name?.Value is { } n && dn.LocalSheetId is null) names[n] = dn.Text ?? "";
        }
        foreach (var entry in sheetEntries)
        {
            if (entry.Id?.Value is not { } rid || workbookPart.GetPartById(rid) is not WorksheetPart part) continue;
            var sheet = Sheet(part, entry, styles, strings, theme, images, names);
            result.Sheets.Add(sheet);
        }

        foreach (var dn in workbook.DefinedNames?.Elements<S.DefinedName>() ?? [])
        {
            var name = new M.DefinedName
            {
                Name = dn.Name?.Value ?? "",
                RefersTo = dn.Text ?? "",
                Comment = dn.Comment?.Value ?? "",
                Hidden = dn.Hidden?.Value ?? false,
            };
            if (dn.LocalSheetId?.Value is { } local) name.Sheet = local;
            if (name.Name.Length > 0) result.Names.Add(name);
        }
        var active = workbook.BookViews?.GetFirstChild<S.WorkbookView>()?.ActiveTab?.Value ?? 0;
        result.ActiveSheet = Math.Min(active, (uint)Math.Max(0, result.Sheets.Count - 1));
        result.Images.AddRange(images.Assets);
        return result;
    }

    private static M.Worksheet Sheet(WorksheetPart part, S.Sheet entry, StyleReader styles, List<string> strings, ThemeInfo theme, ImageCatalog images, IReadOnlyDictionary<string, string> names)
    {
        var ws = part.Worksheet;
        var sheet = new M.Worksheet
        {
            Name = entry.Name?.Value ?? "Sheet",
            Source = part.Uri.ToString(),
            CreationId = StableIds.From($"{part.Uri}#sheet"),
            State = entry.State?.InnerText is { } state && state != "visible" ? state : "",
        };
        if (ws is null) return sheet;

        if (ws.SheetProperties?.TabColor is { } tab && styles.Color(tab) is { } tabColor) sheet.TabColor = tabColor;
        if (ws.SheetFormatProperties is { } format)
        {
            if (format.DefaultRowHeight?.Value is { } h) sheet.DefaultRowHeight = h;
            if (format.DefaultColumnWidth?.Value is { } w) sheet.DefaultColumnWidth = w;
        }
        if (ws.SheetViews?.GetFirstChild<S.SheetView>() is { } view)
        {
            sheet.HideGridLines = view.ShowGridLines?.Value == false;
            if (view.ZoomScale?.Value is { } zoom && zoom != 100) sheet.Zoom = zoom;
            if (view.GetFirstChild<S.Pane>() is { } pane && pane.State?.InnerText is "frozen" or "frozenSplit")
            {
                sheet.Freeze = new M.FreezePanes
                {
                    Rows = (uint)(pane.VerticalSplit?.Value ?? 0),
                    Columns = (uint)(pane.HorizontalSplit?.Value ?? 0),
                };
            }
            if (view.Elements<S.Selection>().LastOrDefault()?.ActiveCell?.Value is { } activeCell) sheet.ActiveCell = activeCell;
        }
        foreach (var col in ws.GetFirstChild<S.Columns>()?.Elements<S.Column>() ?? [])
        {
            var props = new M.ColumnProps
            {
                First = (col.Min?.Value ?? 1) - 1,
                Last = (col.Max?.Value ?? 1) - 1,
                Hidden = col.Hidden?.Value ?? false,
                Style = col.Style?.Value ?? 0,
            };
            if (col.CustomWidth?.Value == true || col.Width?.Value is not null) props.Width = col.Width?.Value ?? 0;
            sheet.Columns.Add(props);
        }

        Cells(ws.GetFirstChild<S.SheetData>(), sheet, strings);
        foreach (var merge in ws.GetFirstChild<S.MergeCells>()?.Elements<S.MergeCell>() ?? [])
        {
            if (merge.Reference?.Value is { } r) sheet.Merges.Add(r);
        }
        Hyperlinks(ws, part, sheet);
        Notes(part, sheet);
        if (PrintWriter.Read(ws) is { } pageSetup) sheet.PageSetup = pageSetup;
        if (PrintWriter.ReadProtection(ws.GetFirstChild<S.SheetProtection>()) is { } protection) sheet.Protection = protection;
        sheet.SparklineGroups.AddRange(SparklineWriter.Read(ws));
        foreach (var pivot in part.PivotTableParts)
        {
            if (pivot.PivotTableDefinition is { } def)
            {
                sheet.FilePivots.Add(new M.FilePivot { Name = def.Name?.Value ?? "", Location = def.Location?.Reference?.Value ?? "" });
            }
        }
        foreach (var cf in ws.Elements<S.ConditionalFormatting>())
        {
            sheet.ConditionalFormats.Add(ConditionalFormat(cf, styles));
        }
        foreach (var dv in ws.GetFirstChild<S.DataValidations>()?.Elements<S.DataValidation>() ?? [])
        {
            sheet.Validations.Add(Validation(dv));
        }
        foreach (var tablePart in part.TableDefinitionParts)
        {
            if (tablePart.Table is { } table) sheet.Tables.Add(Table(table));
        }
        if (part.DrawingsPart is { } drawings)
        {
            Drawings(drawings, sheet, theme, images, names);
        }
        return sheet;
    }

    // ---------------------------------------------------------------- cells

    private static void Cells(S.SheetData? data, M.Worksheet sheet, List<string> strings)
    {
        if (data is null) return;
        var shared = new Dictionary<uint, (string Master, string Formula)>();
        uint nextRow = 0;
        foreach (var row in data.Elements<S.Row>())
        {
            var index = row.RowIndex?.Value is { } ri ? ri - 1 : nextRow;
            nextRow = index + 1;
            var model = new M.CellRow { Index = index, Hidden = row.Hidden?.Value ?? false };
            if (row.CustomHeight?.Value == true && row.Height?.Value is { } height) model.Height = height;
            if (row.CustomFormat?.Value == true && row.StyleIndex?.Value is { } rowStyle) model.Style = rowStyle;
            uint nextColumn = 0;
            foreach (var c in row.Elements<S.Cell>())
            {
                var column = c.CellReference?.Value is { } reference ? CellRef.Parse(reference).Column : nextColumn;
                nextColumn = column + 1;
                var cell = new M.Cell { Column = column, Style = c.StyleIndex?.Value ?? 0 };
                Formula(c, cell, CellRef.Address(index, column), shared);
                Value(c, cell, strings);
                // A cell with no value, formula or style carries nothing.
                if (cell.ValueCase == M.Cell.ValueOneofCase.None && cell.Formula.Length == 0 && cell.Style == 0 && cell.SharedMaster.Length == 0) continue;
                model.Cells.Add(cell);
            }
            if (model.Cells.Count > 0 || model.HasHeight || model.Hidden || model.Style > 0) sheet.Rows.Add(model);
        }
    }

    private static void Formula(S.Cell c, M.Cell cell, string address, Dictionary<uint, (string Master, string Formula)> shared)
    {
        if (c.CellFormula is not { } f) return;
        var text = f.Text ?? "";
        switch (f.FormulaType?.InnerText)
        {
            case "shared" when f.SharedIndex?.Value is { } si:
                if (text.Length > 0)
                {
                    shared[si] = (address, text);
                    cell.Formula = text;
                    cell.SharedMaster = address;
                }
                else if (shared.TryGetValue(si, out var master))
                {
                    // Written out for this cell: the master's formula moved by the offset.
                    var (r0, c0) = CellRef.Parse(master.Master);
                    var (r1, c1) = CellRef.Parse(address);
                    cell.Formula = FormulaShift.Shift(master.Formula, (int)r1 - (int)r0, (int)c1 - (int)c0);
                    cell.SharedMaster = master.Master;
                }
                break;
            case "array":
                cell.Formula = text;
                cell.ArrayRange = f.Reference?.Value ?? address;
                cell.DynamicArray = c.CellMetaIndex?.Value is > 0;
                break;
            case "dataTable":
                // A what-if table: its first result cell describes it; the results are values.
                cell.DataTable = new M.DataTable
                {
                    Range = f.Reference?.Value ?? address,
                    TwoDimensional = f.DataTable2D?.Value ?? false,
                    RowInput = f.DataTableRow?.Value ?? false,
                    Input1 = f.R1?.Value ?? "",
                    Input2 = f.R2?.Value ?? "",
                };
                break;
            default:
                if (text.Length > 0) cell.Formula = text;
                break;
        }
    }

    private static void Value(S.Cell c, M.Cell cell, List<string> strings)
    {
        var raw = c.CellValue?.Text;
        switch (c.DataType?.InnerText)
        {
            case "s":
                if (int.TryParse(raw, NumberStyles.Integer, CultureInfo.InvariantCulture, out var i) && i >= 0 && i < strings.Count) cell.Text = strings[i];
                break;
            case "str":
                cell.Text = raw ?? "";
                break;
            case "inlineStr":
                cell.Text = c.InlineString?.Text?.Text ?? string.Concat(c.InlineString?.Descendants<S.Text>().Select(t => t.Text) ?? []);
                break;
            case "b":
                cell.Boolean = raw is "1" or "true";
                break;
            case "e":
                cell.Error = raw ?? "#N/A";
                break;
            default:
                if (raw is not null && double.TryParse(raw, NumberStyles.Float, CultureInfo.InvariantCulture, out var number)) cell.Number = number;
                break;
        }
    }

    private static void Hyperlinks(S.Worksheet ws, WorksheetPart part, M.Worksheet sheet)
    {
        foreach (var link in ws.GetFirstChild<S.Hyperlinks>()?.Elements<S.Hyperlink>() ?? [])
        {
            if (link.Reference?.Value is not { } reference) continue;
            var target = link.Id?.Value is { } rid
                ? part.HyperlinkRelationships.FirstOrDefault(h => h.Id == rid)?.Uri.ToString()
                : link.Location?.Value is { } location ? $"#{location}" : null;
            if (target is null) continue;
            var (row, column) = CellRef.Parse(reference.Split(':')[0]);
            CellAt(sheet, row, column).Hyperlink = target;
        }
    }

    private static void Notes(WorksheetPart part, M.Worksheet sheet)
    {
        var comments = part.WorksheetCommentsPart?.Comments?.CommentList?.Elements<S.Comment>() ?? [];
        foreach (var comment in comments)
        {
            if (comment.Reference?.Value is not { } reference) continue;
            var text = string.Concat(comment.CommentText?.Descendants<S.Text>().Select(t => t.Text) ?? []);
            var (row, column) = CellRef.Parse(reference);
            CellAt(sheet, row, column).Note = text;
        }
    }

    /// <summary>The cell at a position, added (empty) when the sheet has none there.</summary>
    private static M.Cell CellAt(M.Worksheet sheet, uint row, uint column)
    {
        var r = sheet.Rows.FirstOrDefault(x => x.Index == row);
        if (r is null)
        {
            r = new M.CellRow { Index = row };
            var at = sheet.Rows.TakeWhile(x => x.Index < row).Count();
            sheet.Rows.Insert(at, r);
        }
        var c = r.Cells.FirstOrDefault(x => x.Column == column);
        if (c is null)
        {
            c = new M.Cell { Column = column };
            var at = r.Cells.TakeWhile(x => x.Column < column).Count();
            r.Cells.Insert(at, c);
        }
        return c;
    }

    // ---------------------------------------------------------------- rules, validation, tables

    private static M.ConditionalFormat ConditionalFormat(S.ConditionalFormatting cf, StyleReader styles)
    {
        var result = new M.ConditionalFormat();
        result.Ranges.AddRange((cf.SequenceOfReferences?.InnerText ?? "").Split(' ', StringSplitOptions.RemoveEmptyEntries));
        foreach (var r in cf.Elements<S.ConditionalFormattingRule>())
        {
            var rule = new M.ConditionalRule
            {
                Type = r.Type?.InnerText ?? "",
                Operator = r.Operator?.InnerText ?? "",
                Priority = (uint)Math.Max(0, r.Priority?.Value ?? 0),
                StopIfTrue = r.StopIfTrue?.Value ?? false,
                Text = r.Text?.Value ?? "",
                Rank = r.Rank?.Value ?? 0,
                Percent = r.Percent?.Value ?? false,
                Bottom = r.Bottom?.Value ?? false,
                BelowAverage = r.AboveAverage?.Value == false,
                EqualAverage = r.EqualAverage?.Value ?? false,
                StdDev = (uint)Math.Max(0, r.StdDev?.Value ?? 0),
                TimePeriod = r.TimePeriod?.InnerText ?? "",
            };
            // Text rules carry their kind as the type; their operator is implied.
            if (rule.Type is "containsText" or "notContainsText" or "beginsWith" or "endsWith") rule.Operator = "";
            rule.Formulas.AddRange(r.Elements<S.Formula>().Select(f => f.Text ?? ""));
            if (r.FormatId?.Value is { } dxf && styles.Differential(dxf) is { } look) rule.Format = look;
            if (r.GetFirstChild<S.ColorScale>() is { } scale)
            {
                var cs = new M.ColorScale();
                cs.Points.AddRange(scale.Elements<S.ConditionalFormatValueObject>().Select(Point));
                cs.Colors.AddRange(scale.Elements<S.Color>().Select(c => styles.Color(c) ?? new M.Color { Rgb = "FFFFFF" }));
                rule.ColorScale = cs;
            }
            if (r.GetFirstChild<S.DataBar>() is { } bar)
            {
                var points = bar.Elements<S.ConditionalFormatValueObject>().ToList();
                rule.DataBar = new M.DataBar
                {
                    Min = points.Count > 0 ? Point(points[0]) : null,
                    Max = points.Count > 1 ? Point(points[1]) : null,
                    Color = bar.GetFirstChild<S.Color>() is { } barColor ? styles.Color(barColor) : null,
                    HideValue = bar.ShowValue?.Value == false,
                };
            }
            if (r.GetFirstChild<S.IconSet>() is { } icons)
            {
                var set = new M.IconSet
                {
                    Name = icons.IconSetValue?.InnerText ?? "3TrafficLights1",
                    Reverse = icons.Reverse?.Value ?? false,
                    HideValue = icons.ShowValue?.Value == false,
                };
                set.Points.AddRange(icons.Elements<S.ConditionalFormatValueObject>().Select(Point));
                rule.IconSet = set;
            }
            result.Rules.Add(rule);
        }
        return result;
    }

    private static M.ConditionalValue Point(S.ConditionalFormatValueObject v) =>
        new() { Type = v.Type?.InnerText ?? "min", Value = v.Val?.Value ?? "" };

    private static M.DataValidation Validation(S.DataValidation dv)
    {
        var v = new M.DataValidation
        {
            Type = dv.Type?.InnerText ?? "none",
            Operator = dv.Operator?.InnerText ?? "",
            AllowBlank = dv.AllowBlank?.Value ?? false,
            HideDropdown = dv.ShowDropDown?.Value ?? false,
            PromptTitle = dv.PromptTitle?.Value ?? "",
            Prompt = dv.Prompt?.Value ?? "",
            ErrorStyle = dv.ErrorStyle?.InnerText ?? "",
            ErrorTitle = dv.ErrorTitle?.Value ?? "",
            Error = dv.Error?.Value ?? "",
        };
        v.Ranges.AddRange((dv.SequenceOfReferences?.InnerText ?? "").Split(' ', StringSplitOptions.RemoveEmptyEntries));
        if (dv.Formula1?.Text is { Length: > 0 } f1) v.Formula1 = f1;
        if (dv.Formula2?.Text is { Length: > 0 } f2) v.Formula2 = f2;
        return v;
    }

    private static M.SheetTable Table(S.Table t)
    {
        var info = t.TableStyleInfo;
        var table = new M.SheetTable
        {
            Name = t.DisplayName?.Value ?? t.Name?.Value ?? "Table",
            Range = t.Reference?.Value ?? "A1",
            Style = info?.Name?.Value ?? "",
            TotalsRow = (t.TotalsRowCount?.Value ?? 0) > 0,
            RowStripes = info?.ShowRowStripes?.Value ?? false,
            ColumnStripes = info?.ShowColumnStripes?.Value ?? false,
            FirstColumn = info?.ShowFirstColumn?.Value ?? false,
            LastColumn = info?.ShowLastColumn?.Value ?? false,
        };
        if (t.HeaderRowCount?.Value == 0) table.HeaderRow = false;
        table.AutoFilter = t.AutoFilter is not null;
        foreach (var c in t.TableColumns?.Elements<S.TableColumn>() ?? [])
        {
            var column = new M.TableColumn
            {
                Name = c.Name?.Value ?? "",
                TotalsFunction = c.TotalsRowFunction?.InnerText is { } fn && fn != "none" ? fn : "",
                TotalsLabel = c.TotalsRowLabel?.Value ?? "",
            };
            if (c.CalculatedColumnFormula?.Text is { Length: > 0 } formula) column.Formula = formula;
            if (c.TotalsRowFormula?.Text is { Length: > 0 } total) column.TotalsFormula = total;
            table.Columns.Add(column);
        }
        return table;
    }

    // ---------------------------------------------------------------- charts and pictures

    private static void Drawings(DrawingsPart part, M.Worksheet sheet, ThemeInfo theme, ImageCatalog images, IReadOnlyDictionary<string, string> names)
    {
        var root = part.WorksheetDrawing;
        if (root is null) return;
        var charts = new ChartReader(chartPart => new DrawingReader(theme, rid => images.Add(chartPart, rid) is { } id ? new M.PictureFill { ImageId = id } : null));
        var i = 0;
        foreach (var anchor in root.ChildElements)
        {
            var (from, to) = Anchor(anchor);
            if (from is null) continue;
            var drawing = new M.Drawing { From = from, To = to ?? from.Clone(), CreationId = StableIds.From($"{part.Uri}#{i++}") };
            var frame = anchor.Descendants<Xdr.GraphicFrame>().FirstOrDefault();
            var picture = anchor.Descendants<Xdr.Picture>().FirstOrDefault();
            if (frame is not null)
            {
                drawing.Name = frame.NonVisualGraphicFrameProperties?.NonVisualDrawingProperties?.Name?.Value ?? "";
                drawing.Description = frame.NonVisualGraphicFrameProperties?.NonVisualDrawingProperties?.Description?.Value ?? "";
                var rid = frame.Descendants().FirstOrDefault(d => d.LocalName == "chart")?.GetAttributes().FirstOrDefault(a => a.LocalName == "id").Value;
                if (rid is not null && part.TryGetPartById(rid, out var target) && target is ExtendedChartPart ex)
                {
                    if (ChartExReader.Read(ex, f => names.TryGetValue(f, out var refersTo) ? refersTo : f) is not { } read) continue;
                    drawing.Chart = read.Chart;
                    drawing.CategoriesSource = read.Categories;
                    drawing.SeriesSources.AddRange(read.Series);
                    sheet.Drawings.Add(drawing);
                    continue;
                }
                if (rid is null || charts.Read(part, rid) is not { } chart) continue;
                drawing.Chart = chart;
                var (categories, series) = ChartReader.Sources(part, rid);
                drawing.CategoriesSource = categories;
                drawing.SeriesSources.AddRange(series);
            }
            else if (picture is not null)
            {
                drawing.Name = picture.NonVisualPictureProperties?.NonVisualDrawingProperties?.Name?.Value ?? "";
                drawing.Description = picture.NonVisualPictureProperties?.NonVisualDrawingProperties?.Description?.Value ?? "";
                var embed = picture.BlipFill?.Blip?.Embed?.Value;
                if (embed is null || images.Add(part, embed) is not { } imageId) continue;
                drawing.Picture = new M.Picture { ImageId = imageId };
            }
            else
            {
                continue;
            }
            sheet.Drawings.Add(drawing);
        }
    }

    private static (M.CellAnchor? From, M.CellAnchor? To) Anchor(OpenXmlElement anchor)
    {
        static M.CellAnchor? Marker(OpenXmlCompositeElement? m) => m is null ? null : new M.CellAnchor
        {
            Row = uint.TryParse(m.GetFirstChild<Xdr.RowId>()?.Text, out var r) ? r : 0,
            Column = uint.TryParse(m.GetFirstChild<Xdr.ColumnId>()?.Text, out var c) ? c : 0,
            RowOffset = long.TryParse(m.GetFirstChild<Xdr.RowOffset>()?.Text, out var ro) ? ro : 0,
            ColumnOffset = long.TryParse(m.GetFirstChild<Xdr.ColumnOffset>()?.Text, out var co) ? co : 0,
        };
        return anchor switch
        {
            Xdr.TwoCellAnchor two => (Marker(two.FromMarker), Marker(two.ToMarker)),
            Xdr.OneCellAnchor one => (Marker(one.FromMarker), null),
            _ => (null, null),
        };
    }
}
