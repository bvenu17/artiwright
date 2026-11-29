using System.Globalization;
using DocumentFormat.OpenXml;
using Artiwright.Engine.Pptx.Read;
using M = Artiwright.Model.V1;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace Artiwright.Engine.Xlsx.Read;

/// <summary>A workbook's style sheet as model cell styles: one per cell format (xf), in order.</summary>
internal sealed class StyleReader
{
    // Built-in number formats (ECMA-376 18.8.30) that files name by id only.
    private static readonly Dictionary<uint, string> BuiltIn = new()
    {
        [0] = "General", [1] = "0", [2] = "0.00", [3] = "#,##0", [4] = "#,##0.00",
        [5] = "$#,##0_);($#,##0)", [6] = "$#,##0_);[Red]($#,##0)", [7] = "$#,##0.00_);($#,##0.00)", [8] = "$#,##0.00_);[Red]($#,##0.00)",
        [9] = "0%", [10] = "0.00%", [11] = "0.00E+00", [12] = "# ?/?", [13] = "# ??/??",
        [14] = "m/d/yyyy", [15] = "d-mmm-yy", [16] = "d-mmm", [17] = "mmm-yy", [18] = "h:mm AM/PM",
        [19] = "h:mm:ss AM/PM", [20] = "h:mm", [21] = "h:mm:ss", [22] = "m/d/yy h:mm",
        [37] = "#,##0 ;(#,##0)", [38] = "#,##0 ;[Red](#,##0)", [39] = "#,##0.00;(#,##0.00)",
        [40] = "#,##0.00;[Red](#,##0.00)", [45] = "mm:ss", [46] = "[h]:mm:ss", [47] = "mmss.0",
        [48] = "##0.0E+0", [49] = "@",
    };

    // The legacy color palette files refer to by index (overridable in the style sheet).
    private static readonly string[] DefaultPalette =
    [
        "000000", "FFFFFF", "FF0000", "00FF00", "0000FF", "FFFF00", "FF00FF", "00FFFF",
        "000000", "FFFFFF", "FF0000", "00FF00", "0000FF", "FFFF00", "FF00FF", "00FFFF",
        "800000", "008000", "000080", "808000", "800080", "008080", "C0C0C0", "808080",
        "9999FF", "993366", "FFFFCC", "CCFFFF", "660066", "FF8080", "0066CC", "CCCCFF",
        "000080", "FF00FF", "FFFF00", "00FFFF", "800080", "800000", "008080", "0000FF",
        "00CCFF", "CCFFFF", "CCFFCC", "FFFF99", "99CCFF", "FF99CC", "CC99FF", "FFCC99",
        "3366FF", "33CCCC", "99CC00", "FFCC00", "FF9900", "FF6600", "666699", "969696",
        "003366", "339966", "003300", "333300", "993300", "993366", "333399", "333333",
    ];

    private readonly S.Stylesheet? sheet;
    private readonly string[] palette;
    private readonly Dictionary<uint, string> formats = [];

    public List<M.CellStyle> CellStyles { get; } = [];

    public StyleReader(S.Stylesheet? stylesheet, ThemeInfo theme)
    {
        sheet = stylesheet;
        _ = theme;
        var custom = stylesheet?.Colors?.IndexedColors?.Elements<S.RgbColor>().Select(c => (c.Rgb?.Value ?? "FF000000")[^6..]).ToArray();
        palette = custom is { Length: > 0 } ? custom : DefaultPalette;
        foreach (var f in stylesheet?.NumberingFormats?.Elements<S.NumberingFormat>() ?? [])
        {
            if (f.NumberFormatId?.Value is { } id) formats[id] = f.FormatCode?.Value ?? "General";
        }
        var fonts = stylesheet?.Fonts?.Elements<S.Font>().ToList() ?? [];
        var fills = stylesheet?.Fills?.Elements<S.Fill>().ToList() ?? [];
        var borders = stylesheet?.Borders?.Elements<S.Border>().ToList() ?? [];
        foreach (var xf in stylesheet?.CellFormats?.Elements<S.CellFormat>() ?? [])
        {
            var style = new M.CellStyle();
            var numFmt = xf.NumberFormatId?.Value ?? 0;
            if (numFmt != 0) style.NumberFormat = NumberFormat(numFmt);
            if (xf.FontId?.Value is { } fontId && fontId < fonts.Count) style.Font = Font(fonts[(int)fontId]);
            if (xf.FillId?.Value is { } fillId && fillId < fills.Count && Fill(fills[(int)fillId]) is { } fill) style.Fill = fill;
            if (xf.BorderId?.Value is { } borderId && borderId < borders.Count && Border(borders[(int)borderId]) is { } border) style.Borders = border;
            if (xf.Alignment is { } a && Alignment(a) is { } alignment) style.Alignment = alignment;
            if (xf.Protection is { } p)
            {
                if (p.Locked?.Value is { } locked) style.Locked = locked;
                style.HiddenFormula = p.Hidden?.Value ?? false;
            }
            CellStyles.Add(style);
        }
        if (CellStyles.Count == 0) CellStyles.Add(new M.CellStyle());
    }

    private string NumberFormat(uint id) =>
        formats.TryGetValue(id, out var code) ? code : BuiltIn.TryGetValue(id, out var builtIn) ? builtIn : "General";

    /// <summary>A conditional format's look (dxf).</summary>
    public M.CellStyle? Differential(uint index)
    {
        var dxf = sheet?.DifferentialFormats?.Elements<S.DifferentialFormat>().ElementAtOrDefault((int)index);
        if (dxf is null) return null;
        var style = new M.CellStyle();
        if (dxf.Font is { } font) style.Font = Font(font, differential: true);
        if (dxf.NumberingFormat?.FormatCode?.Value is { } code) style.NumberFormat = code;
        if (dxf.Fill is { } fill && Fill(fill, differential: true) is { } f) style.Fill = f;
        if (dxf.Border is { } border && Border(border) is { } b) style.Borders = b;
        if (dxf.Alignment is { } alignment && Alignment(alignment) is { } a) style.Alignment = a;
        return style;
    }

    private M.CellFont Font(OpenXmlElement font, bool differential = false)
    {
        var f = new M.CellFont();
        foreach (var child in font.ChildElements)
        {
            switch (child)
            {
                case S.Bold b: f.Bold = b.Val?.Value ?? true; break;
                case S.Italic i: f.Italic = i.Val?.Value ?? true; break;
                case S.Strike s: f.Strike = s.Val?.Value ?? true; break;
                case S.Underline u: f.Underline = u.Val?.InnerText ?? "single"; break;
                case S.VerticalTextAlignment v: f.VerticalAlign = v.Val?.InnerText ?? ""; break;
                case S.FontSize size when size.Val?.Value is { } sz: f.Size = sz; break;
                case S.Color color when Color(color) is { } c: f.Color = c; break;
                case S.FontName name: f.Name = name.Val?.Value ?? ""; break;
            }
        }
        // The theme's body font is written without a name of its own.
        if (!differential && font.ChildElements.OfType<S.FontScheme>().FirstOrDefault()?.Val?.InnerText == "minor") f.Name = "";
        return f;
    }

    private M.CellFill? Fill(S.Fill fill, bool differential = false)
    {
        if (fill.GradientFill is { } g)
        {
            var gradient = new M.CellGradient { Angle = g.Degree?.Value ?? 0 };
            foreach (var stop in g.Elements<S.GradientStop>())
            {
                gradient.Stops.Add(new M.CellGradientStop { Position = stop.Position?.Value ?? 0, Color = stop.Color is { } c ? Color(c) : null });
            }
            return new M.CellFill { Gradient = gradient };
        }
        if (fill.PatternFill is not { } p) return null;
        var pattern = p.PatternType?.InnerText ?? (differential ? "solid" : "none");
        if (pattern == "none" && !differential) return null;
        var result = new M.CellFill { Pattern = pattern };
        var fg = p.ForegroundColor is { } f ? Color(f) : null;
        var bg = p.BackgroundColor is { } b ? Color(b) : null;
        if (differential && pattern == "solid")
        {
            // A conditional format's solid fill takes its color from bgColor.
            result.Foreground = bg ?? fg;
            return result;
        }
        if (fg is not null) result.Foreground = fg;
        if (bg is not null && !(pattern == "solid" && p.BackgroundColor?.Indexed?.Value == 64)) result.Background = bg;
        return result;
    }

    private M.StyleBorders? Border(S.Border border)
    {
        var b = new M.StyleBorders
        {
            Left = Edge(border.LeftBorder),
            Right = Edge(border.RightBorder),
            Top = Edge(border.TopBorder),
            Bottom = Edge(border.BottomBorder),
            Diagonal = Edge(border.DiagonalBorder),
            DiagonalUp = border.DiagonalUp?.Value ?? false,
            DiagonalDown = border.DiagonalDown?.Value ?? false,
        };
        return b.Left is null && b.Right is null && b.Top is null && b.Bottom is null && b.Diagonal is null ? null : b;
    }

    private M.BorderEdge? Edge(S.BorderPropertiesType? edge)
    {
        if (edge?.Style?.InnerText is not { Length: > 0 } style || style == "none") return null;
        var e = new M.BorderEdge { Style = style };
        if (edge.Color is { } c && c.Indexed?.Value != 64 && Color(c) is { } color) e.Color = color;
        return e;
    }

    private static M.CellAlignment? Alignment(S.Alignment a)
    {
        var result = new M.CellAlignment
        {
            Horizontal = a.Horizontal?.InnerText is { } h && h != "general" ? h : "",
            Vertical = a.Vertical?.InnerText is { } v && v != "bottom" ? v : "",
            Wrap = a.WrapText?.Value ?? false,
            Indent = a.Indent?.Value ?? 0,
            ShrinkToFit = a.ShrinkToFit?.Value ?? false,
            Rotation = a.TextRotation?.Value switch
            {
                null or 0 => 0,
                255 => 255,
                <= 90 and var r => (int)r,
                var r => 90 - (int)r,
            },
        };
        return result.Equals(new M.CellAlignment()) ? null : result;
    }

    /// <summary>A SpreadsheetML color: theme slot (with tint), ARGB, or the indexed palette.</summary>
    public M.Color? Color(S.ColorType color)
    {
        M.Color? result = null;
        if (color.Theme?.Value is { } theme)
        {
            result = new M.Color
            {
                Theme = theme switch
                {
                    0 => M.ThemeColor.Lt1, 1 => M.ThemeColor.Dk1, 2 => M.ThemeColor.Lt2, 3 => M.ThemeColor.Dk2,
                    4 => M.ThemeColor.Accent1, 5 => M.ThemeColor.Accent2, 6 => M.ThemeColor.Accent3,
                    7 => M.ThemeColor.Accent4, 8 => M.ThemeColor.Accent5, 9 => M.ThemeColor.Accent6,
                    10 => M.ThemeColor.Hlink, 11 => M.ThemeColor.FolHlink,
                    _ => M.ThemeColor.Dk1,
                },
            };
        }
        else if (color.Rgb?.Value is { Length: >= 6 } argb)
        {
            result = new M.Color { Rgb = argb[^6..].ToUpperInvariant() };
            if (argb.Length == 8 && int.TryParse(argb[..2], NumberStyles.HexNumber, CultureInfo.InvariantCulture, out var alpha) && alpha < 255)
            {
                result.Alpha = (int)Math.Round(alpha / 255.0 * 100_000);
            }
        }
        else if (color.Indexed?.Value is { } indexed)
        {
            result = new M.Color { Rgb = indexed < palette.Length ? palette[indexed] : indexed == 65 ? "FFFFFF" : "000000" };
        }
        else if (color.Auto?.Value == true)
        {
            result = new M.Color { Rgb = "000000" };
        }
        if (result is not null && color.Tint?.Value is { } tint && tint != 0)
        {
            // Excel's tint: lighten toward white (positive) or darken toward black (negative).
            if (tint > 0)
            {
                result.LumMod = (int)Math.Round((1 - tint) * 100_000);
                result.LumOff = (int)Math.Round(tint * 100_000);
            }
            else
            {
                result.LumMod = (int)Math.Round((1 + tint) * 100_000);
            }
        }
        return result;
    }
}
