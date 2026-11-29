using DocumentFormat.OpenXml;
using A = DocumentFormat.OpenXml.Drawing;
using M = Artiwright.Model.V1;
using P = DocumentFormat.OpenXml.Presentation;

namespace Artiwright.Engine.Pptx.Read;

/// <summary>A theme as the reader needs it: the model values plus the style lists that p:style refers to.</summary>
internal sealed class ThemeInfo
{
    public M.Theme Model { get; } = new() { Colors = new M.ThemeColors(), Fonts = new M.ThemeFonts() };
    public List<OpenXmlElement> FillStyles { get; } = [];
    public List<OpenXmlElement> BackgroundFillStyles { get; } = [];
    public List<A.Outline> LineStyles { get; } = [];
    public List<A.EffectStyle> EffectStyles { get; } = [];

    /// <summary>bg1/tx1/bg2/tx2 → slot name, from the master's p:clrMap.</summary>
    public Dictionary<string, string> ColorMap { get; } = new()
    {
        ["bg1"] = "lt1", ["tx1"] = "dk1", ["bg2"] = "lt2", ["tx2"] = "dk2",
    };

    /// <summary>The theme part, for images its styles use.</summary>
    public DocumentFormat.OpenXml.Packaging.ThemePart? Part { get; private init; }

    public static ThemeInfo Read(DocumentFormat.OpenXml.Packaging.ThemePart? part) => Read(part?.Theme, part);

    public static ThemeInfo Read(A.Theme? theme, DocumentFormat.OpenXml.Packaging.ThemePart? part = null)
    {
        var info = new ThemeInfo { Part = part };
        if (theme is null) return info;
        info.Model.Name = theme.Name?.Value ?? "";
        var elements = theme.ThemeElements;
        if (elements?.ColorScheme is { } scheme)
        {
            var c = info.Model.Colors;
            c.Dk1 = Slot(scheme.Dark1Color);
            c.Lt1 = Slot(scheme.Light1Color);
            c.Dk2 = Slot(scheme.Dark2Color);
            c.Lt2 = Slot(scheme.Light2Color);
            c.Accent1 = Slot(scheme.Accent1Color);
            c.Accent2 = Slot(scheme.Accent2Color);
            c.Accent3 = Slot(scheme.Accent3Color);
            c.Accent4 = Slot(scheme.Accent4Color);
            c.Accent5 = Slot(scheme.Accent5Color);
            c.Accent6 = Slot(scheme.Accent6Color);
            c.Hlink = Slot(scheme.Hyperlink);
            c.FolHlink = Slot(scheme.FollowedHyperlinkColor);
        }
        if (elements?.FontScheme is { } fonts)
        {
            var f = info.Model.Fonts;
            f.MajorLatin = fonts.MajorFont?.LatinFont?.Typeface?.Value ?? "";
            f.MinorLatin = fonts.MinorFont?.LatinFont?.Typeface?.Value ?? "";
            f.MajorEastAsian = fonts.MajorFont?.EastAsianFont?.Typeface?.Value ?? "";
            f.MinorEastAsian = fonts.MinorFont?.EastAsianFont?.Typeface?.Value ?? "";
            f.MajorComplex = fonts.MajorFont?.ComplexScriptFont?.Typeface?.Value ?? "";
            f.MinorComplex = fonts.MinorFont?.ComplexScriptFont?.Typeface?.Value ?? "";
        }
        if (elements?.FormatScheme is { } format)
        {
            info.FillStyles.AddRange(format.FillStyleList?.ChildElements ?? Enumerable.Empty<OpenXmlElement>());
            info.BackgroundFillStyles.AddRange(format.BackgroundFillStyleList?.ChildElements ?? Enumerable.Empty<OpenXmlElement>());
            info.LineStyles.AddRange(format.LineStyleList?.Elements<A.Outline>() ?? []);
            info.EffectStyles.AddRange(format.EffectStyleList?.Elements<A.EffectStyle>() ?? []);
        }
        return info;
    }

    /// <summary>A copy with the color map of a master (p:clrMap).</summary>
    public ThemeInfo WithColorMap(P.ColorMap? map)
    {
        if (map is null) return this;
        var copy = (ThemeInfo)MemberwiseClone();
        var mapping = new Dictionary<string, string>(ColorMap);
        if (map.Background1?.InnerText is { Length: > 0 } bg1) mapping["bg1"] = bg1;
        if (map.Text1?.InnerText is { Length: > 0 } tx1) mapping["tx1"] = tx1;
        if (map.Background2?.InnerText is { Length: > 0 } bg2) mapping["bg2"] = bg2;
        if (map.Text2?.InnerText is { Length: > 0 } tx2) mapping["tx2"] = tx2;
        copy.colorMapOverride = mapping;
        return copy;
    }

    /// <summary>A copy with a layout's or slide's color map override (p:clrMapOvr), if it has one.</summary>
    public ThemeInfo WithOverride(P.ColorMapOverride? map, out bool overridden)
    {
        overridden = false;
        if (map?.OverrideColorMapping is not { } o) return this;
        overridden = true;
        var copy = (ThemeInfo)MemberwiseClone();
        var mapping = new Dictionary<string, string>(Map);
        if (o.Background1?.InnerText is { Length: > 0 } bg1) mapping["bg1"] = bg1;
        if (o.Text1?.InnerText is { Length: > 0 } tx1) mapping["tx1"] = tx1;
        if (o.Background2?.InnerText is { Length: > 0 } bg2) mapping["bg2"] = bg2;
        if (o.Text2?.InnerText is { Length: > 0 } tx2) mapping["tx2"] = tx2;
        copy.colorMapOverride = mapping;
        return copy;
    }

    /// <summary>The color map as the model holds it, even when it is the default one.</summary>
    public M.ColorMap ExplicitColorMap() => new() { Bg1 = Map["bg1"], Tx1 = Map["tx1"], Bg2 = Map["bg2"], Tx2 = Map["tx2"] };

    private Dictionary<string, string>? colorMapOverride;

    private Dictionary<string, string> Map => colorMapOverride ?? ColorMap;

    public M.ColorMap? ModelColorMap()
    {
        var map = Map;
        if (map["bg1"] == "lt1" && map["tx1"] == "dk1" && map["bg2"] == "lt2" && map["tx2"] == "dk2") return null;
        return new M.ColorMap { Bg1 = map["bg1"], Tx1 = map["tx1"], Bg2 = map["bg2"], Tx2 = map["tx2"] };
    }

    /// <summary>The hex value of a theme slot, through the color map for bg1/tx1/bg2/tx2.</summary>
    public string Hex(M.ThemeColor slot)
    {
        var name = slot switch
        {
            M.ThemeColor.Tx1 => Map["tx1"],
            M.ThemeColor.Bg1 => Map["bg1"],
            M.ThemeColor.Tx2 => Map["tx2"],
            M.ThemeColor.Bg2 => Map["bg2"],
            _ => SlotName(slot),
        };
        var c = Model.Colors;
        var hex = name switch
        {
            "dk1" => c.Dk1, "lt1" => c.Lt1, "dk2" => c.Dk2, "lt2" => c.Lt2,
            "accent1" => c.Accent1, "accent2" => c.Accent2, "accent3" => c.Accent3,
            "accent4" => c.Accent4, "accent5" => c.Accent5, "accent6" => c.Accent6,
            "hlink" => c.Hlink, "folHlink" => c.FolHlink,
            _ => "",
        };
        return hex.Length == 6 ? hex : "000000";
    }

    private static string SlotName(M.ThemeColor slot) => slot switch
    {
        M.ThemeColor.Dk1 => "dk1", M.ThemeColor.Lt1 => "lt1", M.ThemeColor.Dk2 => "dk2", M.ThemeColor.Lt2 => "lt2",
        M.ThemeColor.Accent1 => "accent1", M.ThemeColor.Accent2 => "accent2", M.ThemeColor.Accent3 => "accent3",
        M.ThemeColor.Accent4 => "accent4", M.ThemeColor.Accent5 => "accent5", M.ThemeColor.Accent6 => "accent6",
        M.ThemeColor.Hlink => "hlink", M.ThemeColor.FolHlink => "folHlink",
        _ => "dk1",
    };

    private static string Slot(A.Color2Type? slot)
    {
        foreach (var child in slot?.ChildElements ?? Enumerable.Empty<OpenXmlElement>())
        {
            switch (child)
            {
                case A.RgbColorModelHex hex when hex.Val?.Value is { Length: 6 } v:
                    return v.ToUpperInvariant();
                case A.SystemColor sys:
                    return sys.LastColor?.Value?.ToUpperInvariant() ?? (sys.Val?.InnerText == "window" ? "FFFFFF" : "000000");
            }
        }
        return "";
    }
}
