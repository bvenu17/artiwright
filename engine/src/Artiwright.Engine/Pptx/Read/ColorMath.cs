using System.Globalization;
using M = Artiwright.Model.V1;

namespace Artiwright.Engine.Pptx.Read;

/// <summary>Office color arithmetic: HSL conversions and the a:lumMod … a:hueOff transforms.</summary>
internal static class ColorMath
{
    /// <summary>The color as 6-digit hex with every transform applied (alpha is left to the caller).</summary>
    public static string Resolve(M.Color color, ThemeInfo theme)
    {
        var hex = color.ValueCase switch
        {
            M.Color.ValueOneofCase.Rgb => color.Rgb,
            M.Color.ValueOneofCase.Theme => theme.Hex(color.Theme),
            _ => "000000",
        };
        var (r, g, b) = Rgb(hex);
        if (color.HasLumMod || color.HasLumOff)
        {
            var (h, s, l) = ToHsl(r, g, b);
            l = l * (color.HasLumMod ? color.LumMod / 100_000.0 : 1) + (color.HasLumOff ? color.LumOff / 100_000.0 : 0);
            (r, g, b) = FromHsl(h, s, Math.Clamp(l, 0, 1));
        }
        // Tint and shade work in linear light, as Office applies them.
        if (color.HasTint)
        {
            var t = color.Tint / 100_000.0;
            (r, g, b) = (Encode(Decode(r) * t + (1 - t)), Encode(Decode(g) * t + (1 - t)), Encode(Decode(b) * t + (1 - t)));
        }
        if (color.HasShade)
        {
            var t = color.Shade / 100_000.0;
            (r, g, b) = (Encode(Decode(r) * t), Encode(Decode(g) * t), Encode(Decode(b) * t));
        }
        if (color.HasSatMod || color.HasSatOff || color.HasHueMod || color.HasHueOff)
        {
            var (h, s, l) = ToHsl(r, g, b);
            if (color.HasSatMod) s *= color.SatMod / 100_000.0;
            if (color.HasSatOff) s += color.SatOff / 100_000.0;
            if (color.HasHueMod) h = (h * color.HueMod / 100_000.0 % 1 + 1) % 1;
            if (color.HasHueOff) h = ((h + color.HueOff / 60_000.0 / 360.0) % 1 + 1) % 1;
            (r, g, b) = FromHsl(h, Math.Clamp(s, 0, 1), l);
        }
        return Hex(r, g, b);
    }

    private static double Decode(double c) => c <= 0.04045 ? c / 12.92 : Math.Pow((c + 0.055) / 1.055, 2.4);

    private static double Encode(double c)
    {
        c = Math.Clamp(c, 0, 1);
        return c <= 0.0031308 ? c * 12.92 : 1.055 * Math.Pow(c, 1 / 2.4) - 0.055;
    }

    /// <summary>a:inv, a:gray and a:comp on an RGB value.</summary>
    public static string Special(string hex, string transform)
    {
        var (r, g, b) = Rgb(hex);
        switch (transform)
        {
            case "inv":
                return Hex(1 - r, 1 - g, 1 - b);
            case "gray":
                var y = 0.3 * r + 0.59 * g + 0.11 * b;
                return Hex(y, y, y);
            default:
                var (h, s, l) = ToHsl(r, g, b);
                var (cr, cg, cb) = FromHsl((h + 0.5) % 1, s, l);
                return Hex(cr, cg, cb);
        }
    }

    /// <summary>a:hslClr: hue in 1/60000 degree, saturation and luminance in 1/1000 percent.</summary>
    public static string HslHex(int hue, int sat, int lum)
    {
        var (r, g, b) = FromHsl(hue / 60_000.0 / 360.0 % 1, sat / 100_000.0, lum / 100_000.0);
        return Hex(r, g, b);
    }

    /// <summary>a:scrgbClr: linear RGB in 1/1000 percent, gamma-encoded for display.</summary>
    public static string PercentHex(int r, int g, int b)
    {
        static double Gamma(int v)
        {
            var c = Math.Clamp(v / 100_000.0, 0, 1);
            return c <= 0.0031308 ? c * 12.92 : 1.055 * Math.Pow(c, 1 / 2.4) - 0.055;
        }
        return Hex(Gamma(r), Gamma(g), Gamma(b));
    }

    private static (double R, double G, double B) Rgb(string hex)
    {
        var n = int.TryParse(hex, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out var v) ? v : 0;
        return (((n >> 16) & 255) / 255.0, ((n >> 8) & 255) / 255.0, (n & 255) / 255.0);
    }

    private static string Hex(double r, double g, double b)
    {
        static int C(double v) => (int)Math.Round(Math.Clamp(v, 0, 1) * 255);
        return $"{C(r):X2}{C(g):X2}{C(b):X2}";
    }

    private static (double H, double S, double L) ToHsl(double r, double g, double b)
    {
        var max = Math.Max(r, Math.Max(g, b));
        var min = Math.Min(r, Math.Min(g, b));
        var l = (max + min) / 2;
        if (max - min < 1e-9) return (0, 0, l);
        var d = max - min;
        var s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
        double h;
        if (max == r) h = (g - b) / d + (g < b ? 6 : 0);
        else if (max == g) h = (b - r) / d + 2;
        else h = (r - g) / d + 4;
        return (h / 6, s, l);
    }

    private static (double R, double G, double B) FromHsl(double h, double s, double l)
    {
        if (s < 1e-9) return (l, l, l);
        var q = l < 0.5 ? l * (1 + s) : l + s - l * s;
        var p = 2 * l - q;
        static double Hue(double p, double q, double t)
        {
            t = (t % 1 + 1) % 1;
            if (t < 1.0 / 6) return p + (q - p) * 6 * t;
            if (t < 0.5) return q;
            if (t < 2.0 / 3) return p + (q - p) * (2.0 / 3 - t) * 6;
            return p;
        }
        return (Hue(p, q, h + 1.0 / 3), Hue(p, q, h), Hue(p, q, h - 1.0 / 3));
    }
}

/// <summary>ST_PresetColorVal names (CSS color names, with dk/lt/med abbreviations) as hex.</summary>
internal static class PresetColors
{
    public static string Hex(string? name)
    {
        if (string.IsNullOrEmpty(name)) return "000000";
        var key = name.StartsWith("dk", StringComparison.Ordinal) ? "dark" + name[2..]
            : name.StartsWith("lt", StringComparison.Ordinal) ? "light" + name[2..]
            : name.StartsWith("med", StringComparison.Ordinal) && !name.StartsWith("medium", StringComparison.Ordinal) ? "medium" + name[3..]
            : name;
        return Names.TryGetValue(key.ToLowerInvariant(), out var hex) ? hex : "000000";
    }

    private static readonly Dictionary<string, string> Names = new()
    {
        ["aliceblue"] = "F0F8FF", ["antiquewhite"] = "FAEBD7", ["aqua"] = "00FFFF", ["aquamarine"] = "7FFFD4",
        ["azure"] = "F0FFFF", ["beige"] = "F5F5DC", ["bisque"] = "FFE4C4", ["black"] = "000000",
        ["blanchedalmond"] = "FFEBCD", ["blue"] = "0000FF", ["blueviolet"] = "8A2BE2", ["brown"] = "A52A2A",
        ["burlywood"] = "DEB887", ["cadetblue"] = "5F9EA0", ["chartreuse"] = "7FFF00", ["chocolate"] = "D2691E",
        ["coral"] = "FF7F50", ["cornflowerblue"] = "6495ED", ["cornsilk"] = "FFF8DC", ["crimson"] = "DC143C",
        ["cyan"] = "00FFFF", ["darkblue"] = "00008B", ["darkcyan"] = "008B8B", ["darkgoldenrod"] = "B8860B",
        ["darkgray"] = "A9A9A9", ["darkgrey"] = "A9A9A9", ["darkgreen"] = "006400", ["darkkhaki"] = "BDB76B",
        ["darkmagenta"] = "8B008B", ["darkolivegreen"] = "556B2F", ["darkorange"] = "FF8C00", ["darkorchid"] = "9932CC",
        ["darkred"] = "8B0000", ["darksalmon"] = "E9967A", ["darkseagreen"] = "8FBC8F", ["darkslateblue"] = "483D8B",
        ["darkslategray"] = "2F4F4F", ["darkslategrey"] = "2F4F4F", ["darkturquoise"] = "00CED1", ["darkviolet"] = "9400D3",
        ["deeppink"] = "FF1493", ["deepskyblue"] = "00BFFF", ["dimgray"] = "696969", ["dimgrey"] = "696969",
        ["dodgerblue"] = "1E90FF", ["firebrick"] = "B22222", ["floralwhite"] = "FFFAF0", ["forestgreen"] = "228B22",
        ["fuchsia"] = "FF00FF", ["gainsboro"] = "DCDCDC", ["ghostwhite"] = "F8F8FF", ["gold"] = "FFD700",
        ["goldenrod"] = "DAA520", ["gray"] = "808080", ["grey"] = "808080", ["green"] = "008000",
        ["greenyellow"] = "ADFF2F", ["honeydew"] = "F0FFF0", ["hotpink"] = "FF69B4", ["indianred"] = "CD5C5C",
        ["indigo"] = "4B0082", ["ivory"] = "FFFFF0", ["khaki"] = "F0E68C", ["lavender"] = "E6E6FA",
        ["lavenderblush"] = "FFF0F5", ["lawngreen"] = "7CFC00", ["lemonchiffon"] = "FFFACD", ["lightblue"] = "ADD8E6",
        ["lightcoral"] = "F08080", ["lightcyan"] = "E0FFFF", ["lightgoldenrodyellow"] = "FAFAD2", ["lightgray"] = "D3D3D3",
        ["lightgrey"] = "D3D3D3", ["lightgreen"] = "90EE90", ["lightpink"] = "FFB6C1", ["lightsalmon"] = "FFA07A",
        ["lightseagreen"] = "20B2AA", ["lightskyblue"] = "87CEFA", ["lightslategray"] = "778899", ["lightslategrey"] = "778899",
        ["lightsteelblue"] = "B0C4DE", ["lightyellow"] = "FFFFE0", ["lime"] = "00FF00", ["limegreen"] = "32CD32",
        ["linen"] = "FAF0E6", ["magenta"] = "FF00FF", ["maroon"] = "800000", ["mediumaquamarine"] = "66CDAA",
        ["mediumblue"] = "0000CD", ["mediumorchid"] = "BA55D3", ["mediumpurple"] = "9370DB", ["mediumseagreen"] = "3CB371",
        ["mediumslateblue"] = "7B68EE", ["mediumspringgreen"] = "00FA9A", ["mediumturquoise"] = "48D1CC", ["mediumvioletred"] = "C71585",
        ["midnightblue"] = "191970", ["mintcream"] = "F5FFFA", ["mistyrose"] = "FFE4E1", ["moccasin"] = "FFE4B5",
        ["navajowhite"] = "FFDEAD", ["navy"] = "000080", ["oldlace"] = "FDF5E6", ["olive"] = "808000",
        ["olivedrab"] = "6B8E23", ["orange"] = "FFA500", ["orangered"] = "FF4500", ["orchid"] = "DA70D6",
        ["palegoldenrod"] = "EEE8AA", ["palegreen"] = "98FB98", ["paleturquoise"] = "AFEEEE", ["palevioletred"] = "DB7093",
        ["papayawhip"] = "FFEFD5", ["peachpuff"] = "FFDAB9", ["peru"] = "CD853F", ["pink"] = "FFC0CB",
        ["plum"] = "DDA0DD", ["powderblue"] = "B0E0E6", ["purple"] = "800080", ["red"] = "FF0000",
        ["rosybrown"] = "BC8F8F", ["royalblue"] = "4169E1", ["saddlebrown"] = "8B4513", ["salmon"] = "FA8072",
        ["sandybrown"] = "F4A460", ["seagreen"] = "2E8B57", ["seashell"] = "FFF5EE", ["sienna"] = "A0522D",
        ["silver"] = "C0C0C0", ["skyblue"] = "87CEEB", ["slateblue"] = "6A5ACD", ["slategray"] = "708090",
        ["slategrey"] = "708090", ["snow"] = "FFFAFA", ["springgreen"] = "00FF7F", ["steelblue"] = "4682B4",
        ["tan"] = "D2B48C", ["teal"] = "008080", ["thistle"] = "D8BFD8", ["tomato"] = "FF6347",
        ["turquoise"] = "40E0D0", ["violet"] = "EE82EE", ["wheat"] = "F5DEB3", ["white"] = "FFFFFF",
        ["whitesmoke"] = "F5F5F5", ["yellow"] = "FFFF00", ["yellowgreen"] = "9ACD32",
    };
}
