using System.Globalization;
using DocumentFormat.OpenXml;
using A = DocumentFormat.OpenXml.Drawing;
using M = Artiwright.Model.V1;

namespace Artiwright.Engine.Pptx.Read;

/// <summary>
/// Reads DrawingML colors, fills, lines and effects into the model. Scheme colors stay theme
/// references (so a theme change still applies); colors the model cannot express (several
/// transforms of one kind, HSL, preset names) are resolved to RGB against the theme.
/// </summary>
internal sealed class DrawingReader(ThemeInfo theme, Func<string, M.PictureFill?> pictureFill)
{
    public ThemeInfo Theme => theme;

    /// <summary>Resolves images named by the theme's own styles (r:embed relative to the theme part).</summary>
    public Func<string, M.PictureFill?>? ThemePictureFill { get; init; }

    private Func<string, M.PictureFill?> resolve = pictureFill;

    private T WithThemeImages<T>(Func<T> read)
    {
        if (ThemePictureFill is null) return read();
        var saved = resolve;
        resolve = ThemePictureFill;
        try { return read(); }
        finally { resolve = saved; }
    }

    // ---------------------------------------------------------------- colors

    /// <summary>The color inside a fill or color-holding element (a:solidFill, a:fgClr, a:buClr, …).</summary>
    public M.Color? ColorIn(OpenXmlElement? holder, M.Color? placeholderColor = null)
    {
        if (holder is null) return null;
        foreach (var child in holder.ChildElements)
        {
            if (Color(child, placeholderColor) is { } color) return color;
        }
        return null;
    }

    /// <summary>One color element (a:srgbClr, a:schemeClr, a:sysClr, a:prstClr, a:hslClr, a:scrgbClr).</summary>
    public M.Color? Color(OpenXmlElement element, M.Color? placeholderColor = null)
    {
        M.Color? baseColor = element switch
        {
            A.RgbColorModelHex hex when hex.Val?.Value is { Length: 6 } v => new M.Color { Rgb = v.ToUpperInvariant() },
            A.SchemeColor scheme => Scheme(scheme.Val?.InnerText, placeholderColor),
            A.SystemColor sys => new M.Color { Rgb = SystemColor(sys) },
            A.PresetColor preset => new M.Color { Rgb = PresetColors.Hex(preset.Val?.InnerText) },
            A.HslColor hsl => new M.Color { Rgb = ColorMath.HslHex(hsl.HueValue?.Value ?? 0, hsl.SatValue?.Value ?? 0, hsl.LumValue?.Value ?? 0) },
            A.RgbColorModelPercentage pct => new M.Color { Rgb = ColorMath.PercentHex(pct.RedPortion?.Value ?? 0, pct.GreenPortion?.Value ?? 0, pct.BluePortion?.Value ?? 0) },
            _ => null,
        };
        if (baseColor is null) return null;
        return ApplyTransforms(baseColor, element.ChildElements);
    }

    private M.Color Scheme(string? value, M.Color? placeholderColor)
    {
        if (value == "phClr")
        {
            return placeholderColor?.Clone() ?? new M.Color { Theme = M.ThemeColor.Tx1 };
        }
        return new M.Color { Theme = SchemeSlot(value) };
    }

    public static M.ThemeColor SchemeSlot(string? value) => value switch
    {
        "dk1" => M.ThemeColor.Dk1,
        "lt1" => M.ThemeColor.Lt1,
        "dk2" => M.ThemeColor.Dk2,
        "lt2" => M.ThemeColor.Lt2,
        "accent1" => M.ThemeColor.Accent1,
        "accent2" => M.ThemeColor.Accent2,
        "accent3" => M.ThemeColor.Accent3,
        "accent4" => M.ThemeColor.Accent4,
        "accent5" => M.ThemeColor.Accent5,
        "accent6" => M.ThemeColor.Accent6,
        "hlink" => M.ThemeColor.Hlink,
        "folHlink" => M.ThemeColor.FolHlink,
        "tx1" => M.ThemeColor.Tx1,
        "bg1" => M.ThemeColor.Bg1,
        "tx2" => M.ThemeColor.Tx2,
        "bg2" => M.ThemeColor.Bg2,
        _ => M.ThemeColor.Tx1,
    };

    private static string SystemColor(A.SystemColor sys)
    {
        if (sys.LastColor?.Value is { Length: 6 } last) return last.ToUpperInvariant();
        return sys.Val?.InnerText switch
        {
            "window" or "highlightText" or "btnHighlight" or "3dLight" => "FFFFFF",
            "btnFace" or "menu" => "F0F0F0",
            "grayText" or "btnShadow" => "808080",
            "highlight" => "0078D7",
            _ => "000000",
        };
    }

    /// <summary>Adds transforms to a color. A transform the model already holds is folded in by resolving to RGB.</summary>
    private M.Color ApplyTransforms(M.Color color, OpenXmlElementList transforms)
    {
        foreach (var t in transforms)
        {
            var v = IntVal(t);
            if (v is null) continue;
            var value = v.Value;
            switch (t)
            {
                case A.LuminanceModulation:
                    if (color.HasLumMod || color.HasTint || color.HasShade || color.HasSatMod || color.HasSatOff || color.HasHueMod || color.HasHueOff) color = Flatten(color);
                    color.LumMod = value;
                    break;
                case A.LuminanceOffset:
                    if (color.HasLumOff || color.HasTint || color.HasShade || color.HasSatMod || color.HasSatOff || color.HasHueMod || color.HasHueOff) color = Flatten(color);
                    color.LumOff = value;
                    break;
                case A.Alpha:
                    color.Alpha = value;
                    break;
                case A.AlphaModulationFixed:
                case A.AlphaModulation:
                    color.Alpha = (int)Math.Round((color.HasAlpha ? color.Alpha : 100_000) * (value / 100_000.0));
                    break;
                case A.AlphaOffset:
                    color.Alpha = Math.Clamp((color.HasAlpha ? color.Alpha : 100_000) + value, 0, 100_000);
                    break;
                case A.Tint:
                    if (color.HasTint || color.HasShade || color.HasSatMod || color.HasSatOff || color.HasHueMod || color.HasHueOff) color = Flatten(color);
                    color.Tint = value;
                    break;
                case A.Shade:
                    if (color.HasShade || color.HasSatMod || color.HasSatOff || color.HasHueMod || color.HasHueOff) color = Flatten(color);
                    color.Shade = value;
                    break;
                case A.SaturationModulation:
                    if (color.HasSatMod || color.HasSatOff || color.HasHueMod || color.HasHueOff) color = Flatten(color);
                    color.SatMod = value;
                    break;
                case A.SaturationOffset:
                    if (color.HasSatOff || color.HasHueMod || color.HasHueOff) color = Flatten(color);
                    color.SatOff = value;
                    break;
                case A.HueModulation:
                    if (color.HasHueMod || color.HasHueOff) color = Flatten(color);
                    color.HueMod = value;
                    break;
                case A.HueOffset:
                    if (color.HasHueOff) color = Flatten(color);
                    color.HueOff = value;
                    break;
                case A.Inverse:
                case A.Gray:
                case A.Complement:
                    color = Flatten(color);
                    color.Rgb = ColorMath.Special(color.Rgb, t.LocalName);
                    break;
            }
        }
        return color;
    }

    private static int? IntVal(OpenXmlElement t)
    {
        var attr = t.GetAttributes().FirstOrDefault(a => a.LocalName == "val");
        if (attr.Value is null) return t is A.Inverse or A.Gray or A.Complement ? 0 : null;
        return int.TryParse(attr.Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var v) ? v : null;
    }

    /// <summary>The color as plain RGB (keeping alpha), with every transform applied.</summary>
    public M.Color Flatten(M.Color color)
    {
        var flat = new M.Color { Rgb = ColorMath.Resolve(color, theme) };
        if (color.HasAlpha) flat.Alpha = color.Alpha;
        return flat;
    }

    // ---------------------------------------------------------------- fills

    /// <summary>The fill among an element's children (spPr, bgPr, tcPr, …), or null when none is set.</summary>
    public M.Fill? FillIn(OpenXmlElement? holder, M.Color? placeholderColor = null, M.Fill? groupFill = null)
    {
        if (holder is null) return null;
        foreach (var child in holder.ChildElements)
        {
            if (Fill(child, placeholderColor, groupFill) is { } fill) return fill;
        }
        return null;
    }

    public M.Fill? Fill(OpenXmlElement element, M.Color? placeholderColor = null, M.Fill? groupFill = null) => element switch
    {
        A.NoFill => new M.Fill { None = new M.NoFill() },
        A.SolidFill solid => ColorIn(solid, placeholderColor) is { } c ? new M.Fill { Solid = new M.SolidFill { Color = c } } : new M.Fill { Solid = new M.SolidFill { Color = new M.Color { Rgb = "000000" } } },
        A.GradientFill gradient => Gradient(gradient, placeholderColor),
        A.PatternFill pattern => new M.Fill
        {
            Pattern = new M.PatternFill
            {
                Preset = pattern.Preset?.InnerText ?? "pct5",
                Foreground = ColorIn(pattern.ForegroundColor, placeholderColor) ?? new M.Color { Rgb = "000000" },
                Background = ColorIn(pattern.BackgroundColor, placeholderColor) ?? new M.Color { Rgb = "FFFFFF" },
            },
        },
        A.BlipFill blip => BlipFill(blip, placeholderColor),
        DocumentFormat.OpenXml.Presentation.BlipFill blip => BlipFill(blip, placeholderColor),
        A.GroupFill => groupFill?.Clone(),
        _ => null,
    };

    private M.Fill? Gradient(A.GradientFill gradient, M.Color? placeholderColor)
    {
        var result = new M.GradientFill { RotateWithShape = gradient.RotateWithShape?.Value ?? true };
        foreach (var stop in gradient.GradientStopList?.Elements<A.GradientStop>() ?? [])
        {
            if (ColorIn(stop, placeholderColor) is { } c)
            {
                result.Stops.Add(new M.GradientStop { Position = stop.Position?.Value ?? 0, Color = c });
            }
        }
        if (result.Stops.Count == 0) return null;
        if (result.Stops.Count == 1)
        {
            // A one-stop gradient draws as that color.
            return new M.Fill { Solid = new M.SolidFill { Color = result.Stops[0].Color } };
        }
        if (gradient.GetFirstChild<A.PathGradientFill>() is { } path)
        {
            result.Path = new M.PathShade
            {
                Type = path.Path?.InnerText switch
                {
                    "rect" => M.PathShadeType.Rect,
                    "shape" => M.PathShadeType.Shape,
                    _ => M.PathShadeType.Circle,
                },
            };
        }
        else
        {
            var linear = gradient.GetFirstChild<A.LinearGradientFill>();
            result.Linear = new M.LinearShade { Angle = linear?.Angle?.Value ?? 0, Scaled = linear?.Scaled?.Value ?? false };
        }
        return new M.Fill { Gradient = result };
    }

    private M.Fill? BlipFill(OpenXmlCompositeElement blipFill, M.Color? placeholderColor)
    {
        var blip = blipFill.GetFirstChild<A.Blip>();
        var id = blip?.Embed?.Value ?? blip?.Link?.Value;
        if (id is null || resolve(id) is not { } picture) return null;
        if (blipFill.GetFirstChild<A.SourceRectangle>() is { } src)
        {
            picture.CropLeft = src.Left?.Value ?? 0;
            picture.CropTop = src.Top?.Value ?? 0;
            picture.CropRight = src.Right?.Value ?? 0;
            picture.CropBottom = src.Bottom?.Value ?? 0;
        }
        picture.Tile = blipFill.GetFirstChild<A.Tile>() is not null;
        if (blip!.GetFirstChild<A.AlphaModulationFixed>() is { Amount.Value: var amount })
        {
            picture.Alpha = amount;
        }
        if (Duotone(blip, placeholderColor) is { } duotone) picture.Duotone = duotone;
        if (Lum(blip) is { } lum) picture.Lum = lum;
        return new M.Fill { Picture = picture };
    }

    /// <summary>a:lum on a blip: brightness and contrast.</summary>
    public static M.Luminance? Lum(A.Blip blip) =>
        blip.GetFirstChild<A.LuminanceEffect>() is { } lum && ((lum.Brightness?.Value ?? 0) != 0 || (lum.Contrast?.Value ?? 0) != 0)
            ? new M.Luminance { Bright = lum.Brightness?.Value ?? 0, Contrast = lum.Contrast?.Value ?? 0 }
            : null;

    /// <summary>
    /// a:duotone on a blip: its two colors, dark first. In a theme's fill styles they are often
    /// phClr, the color of the style reference (a background's bg1).
    /// </summary>
    public M.Duotone? Duotone(A.Blip blip, M.Color? placeholderColor = null)
    {
        if (blip.GetFirstChild<A.Duotone>() is not { } duotone) return null;
        var colors = duotone.ChildElements.Select(c => Color(c, placeholderColor)).Where(c => c is not null).ToList();
        return colors.Count == 2 ? new M.Duotone { Dark = colors[0], Light = colors[1] } : null;
    }

    // ---------------------------------------------------------------- lines and effects

    /// <summary>A line (a:ln or a table border), or null when there is none.</summary>
    public M.Line? Line(A.LinePropertiesType? ln, M.Color? placeholderColor = null, M.Line? baseLine = null)
    {
        if (ln is null) return baseLine?.Clone();
        var line = baseLine?.Clone() ?? new M.Line();
        if (ln.Width?.Value is { } w) line.Width = w;
        if (ln.CapType?.InnerText is { Length: > 0 } cap) line.Cap = cap;
        foreach (var child in ln.ChildElements)
        {
            switch (child)
            {
                case A.NoFill or A.SolidFill or A.GradientFill or A.PatternFill:
                    line.Fill = Fill(child, placeholderColor);
                    break;
                case A.PresetDash dash:
                    line.Dash = dash.Val?.InnerText ?? "solid";
                    break;
                case A.CustomDash:
                    line.Dash = "dash";
                    break;
                case A.Round:
                    line.Join = "round";
                    break;
                case A.LineJoinBevel:
                    line.Join = "bevel";
                    break;
                case A.Miter:
                    line.Join = "miter";
                    break;
                case A.HeadEnd head:
                    line.Head = LineEnd(head);
                    break;
                case A.TailEnd tail:
                    line.Tail = LineEnd(tail);
                    break;
            }
        }
        return line;
    }

    private static M.LineEnd? LineEnd(A.LineEndPropertiesType end)
    {
        var type = end.Type?.InnerText ?? "none";
        if (type == "none") return null;
        return new M.LineEnd { Type = type, Width = end.Width?.InnerText ?? "", Length = end.Length?.InnerText ?? "" };
    }

    public M.Effects? Effects(OpenXmlElement? holder, M.Color? placeholderColor = null)
    {
        var list = holder as A.EffectList ?? holder?.GetFirstChild<A.EffectList>();
        if (list?.GetFirstChild<A.OuterShadow>() is not { } shadow) return null;
        return new M.Effects
        {
            OuterShadow = new M.OuterShadow
            {
                Blur = shadow.BlurRadius?.Value ?? 0,
                Distance = shadow.Distance?.Value ?? 0,
                Direction = shadow.Direction?.Value ?? 0,
                Color = ColorIn(shadow, placeholderColor) ?? new M.Color { Rgb = "000000" },
            },
        };
    }

    // ---------------------------------------------------------------- theme style references (p:style)

    /// <summary>The fill a style reference stands for: idx 1–999 in the fill styles, 1001+ in the background styles.</summary>
    public M.Fill? StyleFill(A.FillReference? reference)
    {
        if (reference?.Index?.Value is not { } idx || idx == 0) return reference is null ? null : new M.Fill { None = new M.NoFill() };
        var color = ColorIn(reference);
        var styles = idx >= 1000 ? theme.BackgroundFillStyles : theme.FillStyles;
        var i = (int)(idx >= 1000 ? idx - 1001 : idx - 1);
        if (i < 0 || i >= styles.Count) return color is null ? null : new M.Fill { Solid = new M.SolidFill { Color = color } };
        return WithThemeImages(() => Fill(styles[i], color));
    }

    public M.Line? StyleLine(A.LineReference? reference)
    {
        if (reference?.Index?.Value is not { } idx || idx == 0) return null;
        var color = ColorIn(reference);
        var i = (int)idx - 1;
        if (i < 0 || i >= theme.LineStyles.Count) return null;
        return Line(theme.LineStyles[i], color);
    }

    public M.Effects? StyleEffects(A.EffectReference? reference)
    {
        if (reference?.Index?.Value is not { } idx || idx == 0) return null;
        var i = (int)idx - 1;
        if (i < 0 || i >= theme.EffectStyles.Count) return null;
        return Effects(theme.EffectStyles[i].GetFirstChild<A.EffectList>(), ColorIn(reference));
    }

    public static long Long(string? value) =>
        long.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var v) ? v : 0;
}
