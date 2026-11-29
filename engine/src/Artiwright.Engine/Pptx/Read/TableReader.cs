using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using A = DocumentFormat.OpenXml.Drawing;
using M = Artiwright.Model.V1;

namespace Artiwright.Engine.Pptx.Read;

/// <summary>The deck's table styles (ppt/tableStyles.xml), by style id.</summary>
internal sealed class TableStyles
{
    private readonly Dictionary<string, A.TableStyleEntry> styles = new(StringComparer.OrdinalIgnoreCase);

    public static TableStyles Read(TableStylesPart? part)
    {
        var result = new TableStyles();
        foreach (var style in part?.TableStyleList?.Elements<A.TableStyleEntry>() ?? [])
        {
            if (style.StyleId?.Value is { } id) result.styles[id] = style;
        }
        return result;
    }

    public A.TableStyleEntry? Get(string id) => styles.GetValueOrDefault(id) ?? BuiltIn(id);

    /// <summary>
    /// PowerPoint does not write its built-in table styles into the file; a table names one by id.
    /// The Medium Style 2 family (PowerPoint's default for new tables) is defined here from how
    /// PowerPoint draws it: an accent header row with bold light text, rows tinted with the accent
    /// (alternate rows stronger), thin light borders. Other built-in styles draw unstyled.
    /// </summary>
    private static A.TableStyleEntry? BuiltIn(string id)
    {
        var color = id.ToUpperInvariant() switch
        {
            "{073A0DAA-6AF3-43AB-8588-CEC1D06C72B9}" => "dk1",
            "{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}" => "accent1",
            "{21E4AEA4-8DFA-4A89-87EB-49C32662AFE8}" => "accent2",
            "{F5AB1C69-6EDB-4FF4-983F-18BD219EF322}" => "accent3",
            "{00A15C55-8517-42AA-B614-E9B94910E393}" => "accent4",
            "{7DF18680-E054-41AD-8BC1-D1AEF772440D}" => "accent5",
            "{93296810-A885-4BE3-A3E7-6D5BEEA58F35}" => "accent6",
            _ => null,
        };
        if (color is null) return null;
        string Line(int w) => $"<a:ln w=\"{w}\"><a:solidFill><a:schemeClr val=\"lt1\"/></a:solidFill></a:ln>";
        string Fill(string transform) => $"<a:fill><a:solidFill><a:schemeClr val=\"{color}\">{transform}</a:schemeClr></a:solidFill></a:fill>";
        var bold = "<a:tcTxStyle b=\"on\"><a:fontRef idx=\"minor\"/><a:schemeClr val=\"lt1\"/></a:tcTxStyle>";
        var all = string.Concat(new[] { "left", "right", "top", "bottom", "insideH", "insideV" }.Select(side => $"<a:{side}>{Line(12700)}</a:{side}>"));
        var xml = $"<a:tblStyle xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" styleId=\"{id}\" styleName=\"Medium Style 2\">"
            + $"<a:wholeTbl><a:tcTxStyle><a:fontRef idx=\"minor\"/><a:schemeClr val=\"dk1\"/></a:tcTxStyle><a:tcStyle><a:tcBdr>{all}</a:tcBdr>{Fill("<a:tint val=\"20000\"/>")}</a:tcStyle></a:wholeTbl>"
            + $"<a:band1H><a:tcStyle><a:tcBdr/>{Fill("<a:tint val=\"40000\"/>")}</a:tcStyle></a:band1H>"
            + "<a:band2H><a:tcStyle><a:tcBdr/></a:tcStyle></a:band2H>"
            + $"<a:band1V><a:tcStyle><a:tcBdr/>{Fill("<a:tint val=\"40000\"/>")}</a:tcStyle></a:band1V>"
            + "<a:band2V><a:tcStyle><a:tcBdr/></a:tcStyle></a:band2V>"
            + $"<a:lastCol>{bold}<a:tcStyle><a:tcBdr/>{Fill("")}</a:tcStyle></a:lastCol>"
            + $"<a:firstCol>{bold}<a:tcStyle><a:tcBdr/>{Fill("")}</a:tcStyle></a:firstCol>"
            + $"<a:lastRow>{bold}<a:tcStyle><a:tcBdr><a:top>{Line(38100)}</a:top></a:tcBdr>{Fill("")}</a:tcStyle></a:lastRow>"
            + $"<a:firstRow>{bold}<a:tcStyle><a:tcBdr><a:bottom>{Line(38100)}</a:bottom></a:tcBdr>{Fill("")}</a:tcStyle></a:firstRow>"
            + "</a:tblStyle>";
        return new A.TableStyleEntry(xml);
    }
}

/// <summary>Reads a:tbl into the model, folding the table style's formatting into the cells it applies to.</summary>
internal static class TableReader
{
    public static M.Table Read(A.Table table, PartContext ctx)
    {
        var result = new M.Table();
        var tblPr = table.TableProperties;
        var flags = new M.TableFlags
        {
            FirstRow = tblPr?.FirstRow?.Value ?? false,
            FirstColumn = tblPr?.FirstColumn?.Value ?? false,
            LastRow = tblPr?.LastRow?.Value ?? false,
            LastColumn = tblPr?.LastColumn?.Value ?? false,
            BandRows = tblPr?.BandRow?.Value ?? false,
            BandColumns = tblPr?.BandColumn?.Value ?? false,
        };
        result.Flags = flags;
        result.StyleId = tblPr?.GetFirstChild<A.TableStyleId>()?.Text ?? "";
        foreach (var col in table.TableGrid?.Elements<A.GridColumn>() ?? [])
        {
            result.ColumnWidths.Add(col.Width?.Value ?? 0);
        }
        var rows = table.Elements<A.TableRow>().ToList();
        var style = result.StyleId.Length > 0 ? ctx.TableStyles.Get(result.StyleId) : null;
        for (var r = 0; r < rows.Count; r++)
        {
            var row = new M.TableRow { Height = rows[r].Height?.Value ?? 0 };
            var cells = rows[r].Elements<A.TableCell>().ToList();
            for (var c = 0; c < cells.Count; c++)
            {
                var cell = Cell(cells[c], ctx);
                if (style is not null)
                {
                    ApplyStyle(cell, style, flags, r, c, rows.Count, result.ColumnWidths.Count, ctx.Drawing);
                }
                row.Cells.Add(cell);
            }
            // Pad short rows so the model's grid stays rectangular.
            while (row.Cells.Count < result.ColumnWidths.Count) row.Cells.Add(new M.TableCell { HMerge = true });
            result.Rows.Add(row);
        }
        return result;
    }

    private static M.TableCell Cell(A.TableCell tc, PartContext ctx)
    {
        var cell = new M.TableCell
        {
            GridSpan = tc.GridSpan?.Value ?? 0,
            RowSpan = tc.RowSpan?.Value ?? 0,
            HMerge = tc.HorizontalMerge?.Value ?? false,
            VMerge = tc.VerticalMerge?.Value ?? false,
        };
        if (tc.TextBody is { } body) cell.Text = ctx.Text.Body(body);
        if (tc.TableCellProperties is { } tcPr)
        {
            if (tcPr.LeftMargin?.Value is { } l) cell.MarginLeft = l;
            if (tcPr.RightMargin?.Value is { } r) cell.MarginRight = r;
            if (tcPr.TopMargin?.Value is { } t) cell.MarginTop = t;
            if (tcPr.BottomMargin?.Value is { } b) cell.MarginBottom = b;
            cell.Anchor = tcPr.Anchor?.InnerText switch
            {
                "t" => M.VerticalAnchor.Top,
                "ctr" => M.VerticalAnchor.Middle,
                "b" => M.VerticalAnchor.Bottom,
                _ => M.VerticalAnchor.Unspecified,
            };
            var borders = new M.CellBorders();
            var any = false;
            if (ctx.Drawing.Line(tcPr.LeftBorderLineProperties) is { } left) { borders.Left = left; any = true; }
            if (ctx.Drawing.Line(tcPr.RightBorderLineProperties) is { } right) { borders.Right = right; any = true; }
            if (ctx.Drawing.Line(tcPr.TopBorderLineProperties) is { } top) { borders.Top = top; any = true; }
            if (ctx.Drawing.Line(tcPr.BottomBorderLineProperties) is { } bottom) { borders.Bottom = bottom; any = true; }
            if (any) cell.Borders = borders;
            if (ctx.Drawing.FillIn(tcPr) is { } fill) cell.Fill = fill;
        }
        return cell;
    }

    /// <summary>
    /// The style parts that apply to a cell, weakest first: whole table, banding, first/last column,
    /// first/last row, corners. Cell formatting the file sets itself always wins.
    /// </summary>
    private static void ApplyStyle(M.TableCell cell, A.TableStyleEntry style, M.TableFlags flags, int r, int c, int rows, int cols, DrawingReader drawing)
    {
        var parts = new List<OpenXmlElement?> { style.WholeTable };
        var firstRow = flags.FirstRow && r == 0;
        var lastRow = flags.LastRow && r == rows - 1;
        var firstCol = flags.FirstColumn && c == 0;
        var lastCol = flags.LastColumn && c == cols - 1;
        if (flags.BandRows && !firstRow && !lastRow)
        {
            var band = (r - (flags.FirstRow ? 1 : 0)) % 2 == 0;
            parts.Add(band ? style.Band1Horizontal : style.Band2Horizontal);
        }
        if (flags.BandColumns && !firstCol && !lastCol)
        {
            var band = (c - (flags.FirstColumn ? 1 : 0)) % 2 == 0;
            parts.Add(band ? style.Band1Vertical : style.Band2Vertical);
        }
        if (lastCol) parts.Add(style.LastColumn);
        if (firstCol) parts.Add(style.FirstColumn);
        if (lastRow) parts.Add(style.LastRow);
        if (firstRow) parts.Add(style.FirstRow);
        if (firstRow && lastCol) parts.Add(style.NortheastCell);
        if (firstRow && firstCol) parts.Add(style.NorthwestCell);
        if (lastRow && lastCol) parts.Add(style.SoutheastCell);
        if (lastRow && firstCol) parts.Add(style.SouthwestCell);

        M.Fill? fill = null;
        M.Line? left = null, right = null, top = null, bottom = null;
        M.Color? textColor = null;
        bool? bold = null, italic = null;
        foreach (var part in parts.Where(p => p is not null))
        {
            var tcStyle = part!.GetFirstChild<A.TableCellStyle>();
            if (tcStyle?.GetFirstChild<A.FillProperties>() is { } fillProps && drawing.FillIn(fillProps) is { } f) fill = f;
            else if (tcStyle?.GetFirstChild<A.FillReference>() is { } fillRef && drawing.StyleFill(fillRef) is { } fr) fill = fr;
            if (tcStyle?.TableCellBorders is { } bdr)
            {
                left = Border(c == 0 ? bdr.LeftBorder : bdr.InsideVerticalBorder, drawing) ?? left;
                right = Border(c == cols - 1 ? bdr.RightBorder : bdr.InsideVerticalBorder, drawing) ?? right;
                top = Border(r == 0 ? bdr.TopBorder : bdr.InsideHorizontalBorder, drawing) ?? top;
                bottom = Border(r == rows - 1 ? bdr.BottomBorder : bdr.InsideHorizontalBorder, drawing) ?? bottom;
            }
            if (part.GetFirstChild<A.TableCellTextStyle>() is { } text)
            {
                if (text.Bold?.InnerText is "on") bold = true;
                else if (text.Bold?.InnerText is "off") bold = false;
                if (text.Italic?.InnerText is "on") italic = true;
                else if (text.Italic?.InnerText is "off") italic = false;
                var color = text.ChildElements.Where(ch => ch is not A.FontReference and not A.Fonts).Select(ch => drawing.Color(ch)).FirstOrDefault(x => x is not null)
                    ?? drawing.ColorIn(text.GetFirstChild<A.FontReference>());
                if (color is not null) textColor = color;
            }
        }

        cell.Fill ??= fill;
        if (left is not null || right is not null || top is not null || bottom is not null)
        {
            cell.Borders ??= new M.CellBorders();
            cell.Borders.Left ??= left;
            cell.Borders.Right ??= right;
            cell.Borders.Top ??= top;
            cell.Borders.Bottom ??= bottom;
        }
        if (textColor is not null || bold is not null || italic is not null)
        {
            // Like a shape's font reference: defaults in the cell's own list style.
            cell.Text ??= new M.TextBody();
            while (cell.Text.ListStyle.Count < 9) cell.Text.ListStyle.Add(new M.LevelStyle());
            foreach (var level in cell.Text.ListStyle)
            {
                level.Run ??= new M.RunProps();
                if (textColor is not null && level.Run.Color is null) level.Run.Color = textColor.Clone();
                if (bold is { } b && !level.Run.HasBold) level.Run.Bold = b;
                if (italic is { } i && !level.Run.HasItalic) level.Run.Italic = i;
            }
        }
    }

    private static M.Line? Border(OpenXmlCompositeElement? border, DrawingReader drawing)
    {
        if (border is null) return null;
        if (border.GetFirstChild<A.Outline>() is { } ln) return drawing.Line(ln);
        if (border.GetFirstChild<A.LineReference>() is { } lnRef) return drawing.StyleLine(lnRef);
        return null;
    }
}
