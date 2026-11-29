using Artiwright.Engine.Common;
using M = Artiwright.Model.V1;

namespace Artiwright.Engine.Pptx.Write;

/// <summary>A complete theme: model values with Artiwright defaults for anything left empty.</summary>
internal sealed record ThemeValues(
    string Name,
    string Dk1, string Lt1, string Dk2, string Lt2,
    string Accent1, string Accent2, string Accent3, string Accent4, string Accent5, string Accent6,
    string Hlink, string FolHlink,
    string MajorLatin, string MinorLatin, string MajorEastAsian, string MinorEastAsian, string MajorComplex, string MinorComplex)
{
    public static readonly ThemeValues Default = new(
        "Artiwright",
        "1B1F29", "FFFFFF", "1F2A44", "E8ECF2",
        "2346C8", "D9622B", "0A8A5F", "7A3FC2", "C2185B", "0F8BA8",
        "2346C8", "7A3FC2",
        "Calibri Light", "Calibri", "", "", "", "");

    public static ThemeValues From(M.Theme? theme)
    {
        if (theme is null)
        {
            return Default;
        }
        var c = theme.Colors ?? new M.ThemeColors();
        var f = theme.Fonts ?? new M.ThemeFonts();
        var d = Default;
        return new ThemeValues(
            Or(theme.Name, d.Name),
            Hex(c.Dk1, d.Dk1), Hex(c.Lt1, d.Lt1), Hex(c.Dk2, d.Dk2), Hex(c.Lt2, d.Lt2),
            Hex(c.Accent1, d.Accent1), Hex(c.Accent2, d.Accent2), Hex(c.Accent3, d.Accent3),
            Hex(c.Accent4, d.Accent4), Hex(c.Accent5, d.Accent5), Hex(c.Accent6, d.Accent6),
            Hex(c.Hlink, d.Hlink), Hex(c.FolHlink, d.FolHlink),
            Or(f.MajorLatin, d.MajorLatin), Or(f.MinorLatin, d.MinorLatin),
            f.MajorEastAsian, f.MinorEastAsian, f.MajorComplex, f.MinorComplex);
    }

    private static string Or(string value, string fallback) => string.IsNullOrWhiteSpace(value) ? fallback : value;

    private static string Hex(string value, string fallback) =>
        string.IsNullOrWhiteSpace(value) ? fallback : DrawingMapper.NormalizeHex(value);
}
