using DocumentFormat.OpenXml;
using A = DocumentFormat.OpenXml.Drawing;
using M = Artiwright.Model.V1;

namespace Artiwright.Engine.Common;

/// <summary>Maps model colors, fills, lines and effects to DrawingML elements.</summary>
internal static class DrawingMapper
{
    public static OpenXmlElement Color(M.Color? color)
    {
        OpenXmlCompositeElement element = color?.ValueCase switch
        {
            M.Color.ValueOneofCase.Rgb => new A.RgbColorModelHex { Val = NormalizeHex(color.Rgb) },
            M.Color.ValueOneofCase.Theme => new A.SchemeColor { Val = SchemeColor(color.Theme) },
            _ => new A.RgbColorModelHex { Val = "000000" },
        };
        if (color is null)
        {
            return element;
        }
        // Transform order follows PowerPoint's own output: lumMod, lumOff, alpha.
        if (color.HasLumMod)
        {
            element.AppendChild(new A.LuminanceModulation { Val = Math.Clamp(color.LumMod, 0, 100_000) });
        }
        if (color.HasLumOff)
        {
            element.AppendChild(new A.LuminanceOffset { Val = Math.Clamp(color.LumOff, -100_000, 100_000) });
        }
        // Transforms from imported files, in the order the model applies them.
        if (color.HasTint) element.AppendChild(new A.Tint { Val = Math.Clamp(color.Tint, 0, 100_000) });
        if (color.HasShade) element.AppendChild(new A.Shade { Val = Math.Clamp(color.Shade, 0, 100_000) });
        if (color.HasSatMod) element.AppendChild(new A.SaturationModulation { Val = color.SatMod });
        if (color.HasSatOff) element.AppendChild(new A.SaturationOffset { Val = color.SatOff });
        if (color.HasHueMod) element.AppendChild(new A.HueModulation { Val = color.HueMod });
        if (color.HasHueOff) element.AppendChild(new A.HueOffset { Val = color.HueOff });
        if (color.HasAlpha)
        {
            element.AppendChild(new A.Alpha { Val = Math.Clamp(color.Alpha, 0, 100_000) });
        }
        return element;
    }

    /// <summary>
    /// Turns an image asset id into a relationship id of the part being written, for picture fills.
    /// Set by the part writer while it writes (the engine runs one export at a time per thread).
    /// </summary>
    [ThreadStatic]
    public static Func<string, string>? ImageRelationship;

    /// <summary>Returns the fill element for a model fill, or null when the model leaves it unset (inherit).</summary>
    public static OpenXmlElement? Fill(M.Fill? fill) => fill?.KindCase switch
    {
        M.Fill.KindOneofCase.None_ => new A.NoFill(),  // "None" (no underscore) means unset
        M.Fill.KindOneofCase.Solid => new A.SolidFill(Color(fill.Solid.Color)),
        M.Fill.KindOneofCase.Gradient => Gradient(fill.Gradient),
        M.Fill.KindOneofCase.Pattern => Pattern(fill.Pattern),
        M.Fill.KindOneofCase.Picture => PictureFill(fill.Picture),
        _ => null,
    };

    private static A.BlipFill? PictureFill(M.PictureFill picture)
    {
        if (ImageRelationship is null || picture.ImageId.Length == 0) return null;
        var blip = new A.Blip { Embed = ImageRelationship(picture.ImageId) };
        if (picture.HasAlpha && picture.Alpha < 100_000) blip.AppendChild(new A.AlphaModulationFixed { Amount = Math.Clamp(picture.Alpha, 0, 100_000) });
        if (Lum(picture.Lum) is { } lum) blip.AppendChild(lum);
        if (picture.Duotone is { Dark: { } dark, Light: { } light }) blip.AppendChild(new A.Duotone(Color(dark), Color(light)));
        var fill = new A.BlipFill(blip) { RotateWithShape = true };
        if ((picture.CropLeft | picture.CropTop | picture.CropRight | picture.CropBottom) != 0)
        {
            fill.AppendChild(new A.SourceRectangle { Left = picture.CropLeft, Top = picture.CropTop, Right = picture.CropRight, Bottom = picture.CropBottom });
        }
        fill.AppendChild<OpenXmlElement>(picture.Tile ? new A.Tile() : new A.Stretch(new A.FillRectangle()));
        return fill;
    }

    /// <summary>a:lum for a model luminance, or null when it changes nothing.</summary>
    public static A.LuminanceEffect? Lum(M.Luminance? lum) =>
        lum is { } l && (l.Bright != 0 || l.Contrast != 0)
            ? new A.LuminanceEffect { Brightness = Math.Clamp(l.Bright, -100_000, 100_000), Contrast = Math.Clamp(l.Contrast, -100_000, 100_000) }
            : null;

    private static A.GradientFill Gradient(M.GradientFill gradient)
    {
        if (gradient.Stops.Count < 2)
        {
            throw new ArgumentException("A gradient fill needs at least two stops.");
        }
        var stops = new A.GradientStopList(gradient.Stops
            .OrderBy(s => s.Position)
            .Select(s => new A.GradientStop(Color(s.Color)) { Position = Math.Clamp(s.Position, 0, 100_000) }));
        var result = new A.GradientFill(stops) { RotateWithShape = gradient.RotateWithShape };
        switch (gradient.ShadeCase)
        {
            case M.GradientFill.ShadeOneofCase.Path:
                result.AppendChild(new A.PathGradientFill(
                    new A.FillToRectangle { Left = 50_000, Top = 50_000, Right = 50_000, Bottom = 50_000 })
                {
                    Path = gradient.Path.Type switch
                    {
                        M.PathShadeType.Rect => A.PathShadeValues.Rectangle,
                        M.PathShadeType.Shape => A.PathShadeValues.Shape,
                        _ => A.PathShadeValues.Circle,
                    },
                });
                break;
            default:
                var angle = gradient.Linear?.Angle ?? 5_400_000;
                result.AppendChild(new A.LinearGradientFill
                {
                    Angle = ((angle % 21_600_000) + 21_600_000) % 21_600_000,
                    Scaled = gradient.Linear?.Scaled ?? false,
                });
                break;
        }
        return result;
    }

    private static A.PatternFill Pattern(M.PatternFill pattern) =>
        new(new A.ForegroundColor(Color(pattern.Foreground)), new A.BackgroundColor(Color(pattern.Background ?? new M.Color { Rgb = "FFFFFF" })))
        {
            Preset = Enums.Check(new A.PresetPatternValues(pattern.Preset), "pattern preset"),
        };

    public static A.Outline? Outline(M.Line? line)
    {
        if (line is null)
        {
            return null;
        }
        var outline = new A.Outline();
        if (line.HasWidth)
        {
            outline.Width = (int)Math.Clamp(line.Width, 0, 20_116_800);
        }
        if (line.Cap.Length > 0)
        {
            outline.CapType = Enums.Check(new A.LineCapValues(line.Cap), "line cap");
        }
        // CT_LineProperties child order: fill, prstDash, join, headEnd, tailEnd.
        if (Fill(line.Fill) is { } fill)
        {
            outline.AppendChild(fill);
        }
        if (line.Dash.Length > 0)
        {
            outline.AppendChild(new A.PresetDash { Val = Enums.Check(new A.PresetLineDashValues(line.Dash), "line dash") });
        }
        switch (line.Join)
        {
            case "":
                break;
            case "round":
                outline.AppendChild(new A.Round());
                break;
            case "bevel":
                outline.AppendChild(new A.LineJoinBevel());
                break;
            case "miter":
                outline.AppendChild(new A.Miter { Limit = 800_000 });
                break;
            default:
                throw new ArgumentException($"Line join '{line.Join}' must be round, bevel or miter.");
        }
        if (line.Head is { Type.Length: > 0 } head)
        {
            outline.AppendChild(LineEnd(new A.HeadEnd(), head));
        }
        if (line.Tail is { Type.Length: > 0 } tail)
        {
            outline.AppendChild(LineEnd(new A.TailEnd(), tail));
        }
        return outline;
    }

    private static T LineEnd<T>(T element, M.LineEnd end) where T : A.LineEndPropertiesType
    {
        element.Type = Enums.Check(new A.LineEndValues(end.Type), "line end type");
        if (end.Width.Length > 0)
        {
            element.Width = Enums.Check(new A.LineEndWidthValues(end.Width), "line end width");
        }
        if (end.Length.Length > 0)
        {
            element.Length = Enums.Check(new A.LineEndLengthValues(end.Length), "line end length");
        }
        return element;
    }

    public static A.EffectList? Effects(M.Effects? effects)
    {
        if (effects?.OuterShadow is not { } shadow)
        {
            return null;
        }
        return new A.EffectList(new A.OuterShadow(Color(shadow.Color))
        {
            BlurRadius = Math.Clamp(shadow.Blur, 0, 2_147_483_647),
            Distance = Math.Clamp(shadow.Distance, 0, 2_147_483_647),
            Direction = ((shadow.Direction % 21_600_000) + 21_600_000) % 21_600_000,
            RotateWithShape = false,
        });
    }

    public static string NormalizeHex(string value)
    {
        var hex = value.Trim().TrimStart('#').ToUpperInvariant();
        if (hex.Length != 6 || !hex.All(Uri.IsHexDigit))
        {
            throw new ArgumentException($"Color '{value}' is not a 6-digit hex value like '2346C8'.", nameof(value));
        }
        return hex;
    }

    public static A.SchemeColorValues SchemeColor(M.ThemeColor color) => color switch
    {
        M.ThemeColor.Dk1 => A.SchemeColorValues.Dark1,
        M.ThemeColor.Lt1 => A.SchemeColorValues.Light1,
        M.ThemeColor.Dk2 => A.SchemeColorValues.Dark2,
        M.ThemeColor.Lt2 => A.SchemeColorValues.Light2,
        M.ThemeColor.Accent1 => A.SchemeColorValues.Accent1,
        M.ThemeColor.Accent2 => A.SchemeColorValues.Accent2,
        M.ThemeColor.Accent3 => A.SchemeColorValues.Accent3,
        M.ThemeColor.Accent4 => A.SchemeColorValues.Accent4,
        M.ThemeColor.Accent5 => A.SchemeColorValues.Accent5,
        M.ThemeColor.Accent6 => A.SchemeColorValues.Accent6,
        M.ThemeColor.Hlink => A.SchemeColorValues.Hyperlink,
        M.ThemeColor.FolHlink => A.SchemeColorValues.FollowedHyperlink,
        M.ThemeColor.Tx1 => A.SchemeColorValues.Text1,
        M.ThemeColor.Bg1 => A.SchemeColorValues.Background1,
        M.ThemeColor.Tx2 => A.SchemeColorValues.Text2,
        M.ThemeColor.Bg2 => A.SchemeColorValues.Background2,
        _ => A.SchemeColorValues.Text1,
    };
}
