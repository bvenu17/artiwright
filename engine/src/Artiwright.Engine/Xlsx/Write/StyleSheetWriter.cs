using System.Globalization;
using DocumentFormat.OpenXml;
using Artiwright.Engine.Common;
using M = Artiwright.Model.V1;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace Artiwright.Engine.Xlsx.Write;

/// <summary>
/// The workbook's style sheet: each model CellStyle becomes one cell format (xf) at the same index,
/// built from deduplicated fonts, fills, borders and number formats. Conditional-format looks are
/// added as differential formats (dxf).
/// </summary>
internal interface IStyleSink
{
    /// <summary>A differential format (dxf) for a conditional-format look; returns its index.</summary>
    uint Differential(M.CellStyle look);
}

internal sealed class StyleSheetWriter : IStyleSink
{
    // Excel's built-in number formats that need no numFmt entry (ECMA-376 18.8.30).
    internal static readonly Dictionary<string, uint> BuiltIn = new()
    {
        ["General"] = 0, ["0"] = 1, ["0.00"] = 2, ["#,##0"] = 3, ["#,##0.00"] = 4,
        ["0%"] = 9, ["0.00%"] = 10, ["0.00E+00"] = 11, ["# ?/?"] = 12, ["# ??/??"] = 13,
        ["d-mmm-yy"] = 15, ["d-mmm"] = 16, ["mmm-yy"] = 17, ["h:mm AM/PM"] = 18,
        ["h:mm:ss AM/PM"] = 19, ["h:mm"] = 20, ["h:mm:ss"] = 21, ["m/d/yy h:mm"] = 22,
        ["#,##0 ;(#,##0)"] = 37, ["#,##0 ;[Red](#,##0)"] = 38, ["#,##0.00;(#,##0.00)"] = 39,
        ["#,##0.00;[Red](#,##0.00)"] = 40, ["mm:ss"] = 45, ["[h]:mm:ss"] = 46, ["mmss.0"] = 47,
        ["##0.0E+0"] = 48, ["@"] = 49,
    };

    private readonly string bodyFont;
    private readonly List<string> fonts = [];
    private readonly List<string> fills = [];
    private readonly List<string> borders = [];
    private readonly Dictionary<string, uint> numberFormats = [];
    private readonly List<S.CellFormat> cellFormats = [];
    private readonly List<S.DifferentialFormat> differential = [];
    private readonly List<OpenXmlElement> fontElements = [];
    private readonly List<OpenXmlElement> fillElements = [];
    private readonly List<OpenXmlElement> borderElements = [];

    public StyleSheetWriter(IReadOnlyList<M.CellStyle> styles, string bodyFont)
    {
        this.bodyFont = bodyFont;
        // Excel requires the first two fills to be "none" and "gray125".
        Add(fills, fillElements, new S.Fill(new S.PatternFill { PatternType = S.PatternValues.None }));
        Add(fills, fillElements, new S.Fill(new S.PatternFill { PatternType = S.PatternValues.Gray125 }));
        // Index 0 is the default style, whether or not the model lists one.
        var list = styles.Count > 0 ? styles : [new M.CellStyle()];
        foreach (var style in list)
        {
            cellFormats.Add(CellFormat(style));
        }
    }

    public int Count => cellFormats.Count;

    /// <summary>A differential format for a conditional-format rule; returns its index.</summary>
    public uint Differential(M.CellStyle look)
    {
        var dxf = new S.DifferentialFormat();
        if (look.Font is { } f)
        {
            dxf.AppendChild(Font(f, differential: true));
        }
        if (look.NumberFormat.Length > 0)
        {
            dxf.AppendChild(new S.NumberingFormat { NumberFormatId = NumberFormatId(look.NumberFormat), FormatCode = look.NumberFormat });
        }
        if (look.Fill is { } fill && (fill.Pattern.Length > 0 || fill.Gradient is not null))
        {
            dxf.AppendChild(Fill(fill, differential: true));
        }
        if (look.Alignment is { } a)
        {
            dxf.AppendChild(Alignment(a));
        }
        if (look.Borders is { } b)
        {
            dxf.AppendChild(Border(b));
        }
        differential.Add(dxf);
        return (uint)(differential.Count - 1);
    }

    public S.Stylesheet Build()
    {
        var sheet = new S.Stylesheet();
        if (numberFormats.Count > 0)
        {
            sheet.AppendChild(new S.NumberingFormats(numberFormats.Select(kv => new S.NumberingFormat { NumberFormatId = kv.Value, FormatCode = kv.Key }))
            { Count = (uint)numberFormats.Count });
        }
        if (fontElements.Count == 0)
        {
            Index(new M.CellFont(), fonts, fontElements, f => Font(f, differential: false));
        }
        sheet.AppendChild(new S.Fonts(fontElements.Select(e => e.CloneNode(true))) { Count = (uint)fontElements.Count });
        sheet.AppendChild(new S.Fills(fillElements.Select(e => e.CloneNode(true))) { Count = (uint)fillElements.Count });
        if (borderElements.Count == 0)
        {
            Index(new M.StyleBorders(), borders, borderElements, Border);
        }
        sheet.AppendChild(new S.Borders(borderElements.Select(e => e.CloneNode(true))) { Count = (uint)borderElements.Count });
        sheet.AppendChild(new S.CellStyleFormats(new S.CellFormat { NumberFormatId = 0, FontId = 0, FillId = 0, BorderId = 0 }) { Count = 1 });
        sheet.AppendChild(new S.CellFormats(cellFormats) { Count = (uint)cellFormats.Count });
        sheet.AppendChild(new S.CellStyles(new S.CellStyle { Name = "Normal", FormatId = 0, BuiltinId = 0 }) { Count = 1 });
        sheet.AppendChild(new S.DifferentialFormats(differential) { Count = (uint)differential.Count });
        sheet.AppendChild(new S.TableStyles { Count = 0, DefaultTableStyle = "TableStyleMedium2", DefaultPivotStyle = "PivotStyleLight16" });
        return sheet;
    }

    // ------------------------------------------------------------------ cell formats

    private S.CellFormat CellFormat(M.CellStyle style)
    {
        var font = Index(style.Font ?? new M.CellFont(), fonts, fontElements, f => Font(f, differential: false));
        var fill = style.Fill is { } f && (f.Pattern.Length > 0 || f.Gradient is not null)
            ? Index(f, fills, fillElements, x => Fill(x, differential: false))
            : 0;
        var border = Index(style.Borders ?? new M.StyleBorders(), borders, borderElements, Border);
        var format = style.NumberFormat.Length > 0 ? NumberFormatId(style.NumberFormat) : 0;
        var xf = new S.CellFormat { NumberFormatId = format, FontId = font, FillId = fill, BorderId = border, FormatId = 0 };
        if (format != 0) xf.ApplyNumberFormat = true;
        if (font != 0) xf.ApplyFont = true;
        if (fill != 0) xf.ApplyFill = true;
        if (border != 0) xf.ApplyBorder = true;
        if (style.Alignment is { } a && Alignment(a) is { HasAttributes: true } alignment)
        {
            xf.ApplyAlignment = true;
            xf.AppendChild(alignment);
        }
        if (style.HasLocked || style.HiddenFormula)
        {
            xf.ApplyProtection = true;
            var protection = new S.Protection();
            if (style.HasLocked) protection.Locked = style.Locked;
            if (style.HiddenFormula) protection.Hidden = true;
            xf.AppendChild(protection);
        }
        return xf;
    }

    private uint NumberFormatId(string code)
    {
        if (BuiltIn.TryGetValue(code, out var id))
        {
            return id;
        }
        if (!numberFormats.TryGetValue(code, out id))
        {
            // Custom formats are numbered from 164.
            id = (uint)(164 + numberFormats.Count);
            numberFormats[code] = id;
        }
        return id;
    }

    private static uint Index<T>(T model, List<string> keys, List<OpenXmlElement> elements, Func<T, OpenXmlElement> build)
        where T : Google.Protobuf.IMessage
    {
        var element = build(model);
        return Add(keys, elements, element);
    }

    private static uint Add(List<string> keys, List<OpenXmlElement> elements, OpenXmlElement element)
    {
        var key = element.OuterXml;
        var at = keys.IndexOf(key);
        if (at >= 0)
        {
            return (uint)at;
        }
        keys.Add(key);
        elements.Add(element);
        return (uint)(keys.Count - 1);
    }

    // ------------------------------------------------------------------ parts of a style

    private S.Font Font(M.CellFont f, bool differential) => FontElement(f, differential, bodyFont);

    /// <summary>A font element; a font without a name is the theme body font.</summary>
    internal static S.Font FontElement(M.CellFont f, bool differential, string bodyFont)
    {
        var font = new S.Font();
        if (f.Bold) font.AppendChild(new S.Bold());
        if (f.Italic) font.AppendChild(new S.Italic());
        if (f.Strike) font.AppendChild(new S.Strike());
        if (f.Underline.Length > 0)
        {
            font.AppendChild(new S.Underline { Val = Enums.Check(new S.UnderlineValues(f.Underline), "underline") });
        }
        if (f.VerticalAlign.Length > 0)
        {
            font.AppendChild(new S.VerticalTextAlignment { Val = Enums.Check(new S.VerticalAlignmentRunValues(f.VerticalAlign), "vertical alignment") });
        }
        if (!differential || f.HasSize)
        {
            font.AppendChild(new S.FontSize { Val = f.HasSize ? f.Size : 11 });
        }
        if (f.Color is { } color)
        {
            font.AppendChild(Color<S.Color>(color));
        }
        else if (!differential)
        {
            font.AppendChild(new S.Color { Theme = 1 });
        }
        if (!differential)
        {
            font.AppendChild(new S.FontName { Val = f.Name.Length > 0 ? f.Name : bodyFont });
            font.AppendChild(new S.FontFamilyNumbering { Val = 2 });
            if (f.Name.Length == 0)
            {
                font.AppendChild(new S.FontScheme { Val = S.FontSchemeValues.Minor });
            }
        }
        else if (f.Name.Length > 0)
        {
            font.AppendChild(new S.FontName { Val = f.Name });
        }
        return font;
    }

    internal static S.Fill Fill(M.CellFill f, bool differential)
    {
        if (f.Gradient is { } g)
        {
            var gradient = new S.GradientFill { Degree = g.Angle };
            foreach (var stop in g.Stops)
            {
                gradient.AppendChild(new S.GradientStop(Color<S.Color>(stop.Color)) { Position = stop.Position });
            }
            return new S.Fill(gradient);
        }
        var pattern = new S.PatternFill { PatternType = Enums.Check(new S.PatternValues(f.Pattern), "fill pattern") };
        if (differential && f.Pattern == "solid")
        {
            // A conditional format's solid fill takes its color from bgColor (Excel's convention).
            pattern.AppendChild(Color<S.BackgroundColor>(f.Foreground ?? f.Background ?? new M.Color { Rgb = "FFFF00" }));
            return new S.Fill(pattern);
        }
        if (f.Foreground is { } fg)
        {
            pattern.AppendChild(Color<S.ForegroundColor>(fg));
        }
        if (f.Background is { } bg)
        {
            pattern.AppendChild(Color<S.BackgroundColor>(bg));
        }
        else if (f.Pattern == "solid")
        {
            pattern.AppendChild(new S.BackgroundColor { Indexed = 64 });
        }
        return new S.Fill(pattern);
    }

    internal static S.Border Border(M.StyleBorders b)
    {
        var border = new S.Border(
            Edge<S.LeftBorder>(b.Left),
            Edge<S.RightBorder>(b.Right),
            Edge<S.TopBorder>(b.Top),
            Edge<S.BottomBorder>(b.Bottom),
            Edge<S.DiagonalBorder>(b.Diagonal));
        if (b.DiagonalUp) border.DiagonalUp = true;
        if (b.DiagonalDown) border.DiagonalDown = true;
        return border;
    }

    private static T Edge<T>(M.BorderEdge? edge) where T : S.BorderPropertiesType, new()
    {
        var element = new T();
        if (edge is null || edge.Style.Length == 0)
        {
            return element;
        }
        element.Style = Enums.Check(new S.BorderStyleValues(edge.Style), "border style");
        element.AppendChild(edge.Color is { } c ? Color<S.Color>(c) : new S.Color { Indexed = 64 });
        return element;
    }

    internal static S.Alignment Alignment(M.CellAlignment a)
    {
        var alignment = new S.Alignment();
        if (a.Horizontal.Length > 0) alignment.Horizontal = Enums.Check(new S.HorizontalAlignmentValues(a.Horizontal), "horizontal alignment");
        if (a.Vertical.Length > 0) alignment.Vertical = Enums.Check(new S.VerticalAlignmentValues(a.Vertical), "vertical alignment");
        if (a.Wrap) alignment.WrapText = true;
        if (a.Indent > 0) alignment.Indent = a.Indent;
        if (a.ShrinkToFit) alignment.ShrinkToFit = true;
        if (a.Rotation != 0)
        {
            // Excel stores 1–90 as is, -1 to -90 as 91–180, and 255 for stacked text.
            alignment.TextRotation = a.Rotation switch
            {
                255 => 255U,
                > 0 and <= 90 => (uint)a.Rotation,
                < 0 and >= -90 => (uint)(90 - a.Rotation),
                _ => throw new ArgumentException($"Text rotation must be -90 to 90 degrees, or 255 for stacked text; got {a.Rotation}."),
            };
        }
        return alignment;
    }

    /// <summary>
    /// A SpreadsheetML color. Theme slots follow Excel's numbering (0 = Background 1, 1 = Text 1, …);
    /// lighten/darken become a tint.
    /// </summary>
    public static T Color<T>(M.Color color) where T : S.ColorType, new()
    {
        var c = new T();
        if (color.ValueCase == M.Color.ValueOneofCase.Rgb)
        {
            var alpha = color.HasAlpha ? (int)Math.Round(Math.Clamp(color.Alpha, 0, 100_000) / 100_000.0 * 255) : 255;
            c.Rgb = alpha.ToString("X2", CultureInfo.InvariantCulture) + DrawingMapper.NormalizeHex(color.Rgb);
        }
        else
        {
            c.Theme = color.Theme switch
            {
                M.ThemeColor.Lt1 or M.ThemeColor.Bg1 => 0U,
                M.ThemeColor.Dk1 or M.ThemeColor.Tx1 => 1U,
                M.ThemeColor.Lt2 or M.ThemeColor.Bg2 => 2U,
                M.ThemeColor.Dk2 or M.ThemeColor.Tx2 => 3U,
                M.ThemeColor.Accent1 => 4U,
                M.ThemeColor.Accent2 => 5U,
                M.ThemeColor.Accent3 => 6U,
                M.ThemeColor.Accent4 => 7U,
                M.ThemeColor.Accent5 => 8U,
                M.ThemeColor.Accent6 => 9U,
                M.ThemeColor.Hlink => 10U,
                M.ThemeColor.FolHlink => 11U,
                _ => throw new ArgumentException("A theme color needs a slot (accent1, tx1, …)."),
            };
        }
        if (color.HasLumOff && color.LumOff > 0)
        {
            c.Tint = Math.Round(color.LumOff / 100_000.0, 4);
        }
        else if (color.HasLumMod && color.LumMod < 100_000)
        {
            c.Tint = -Math.Round(1 - color.LumMod / 100_000.0, 4);
        }
        return c;
    }
}
