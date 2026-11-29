using System.Globalization;
using DocumentFormat.OpenXml;
using S = DocumentFormat.OpenXml.Spreadsheet;
using X14 = DocumentFormat.OpenXml.Office2010.Excel;
using XM = DocumentFormat.OpenXml.Office.Excel;
using M = Artiwright.Model.V1;

namespace Artiwright.Engine.Xlsx.Write;

/// <summary>Sparklines: Excel 2010's x14:sparklineGroups in the worksheet's extension list.</summary>
public static class SparklineWriter
{
    /// <summary>The extension URI Excel uses for sparkline groups.</summary>
    public const string Uri = "{05C60535-1F16-4fd2-B633-F4F36F0B64E0}";

    private const string X14Ns = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
    private const string XmNs = "http://schemas.microsoft.com/office/excel/2006/main";

    /// <summary>The worksheet extension holding the sheet's sparklines, or null when it has none.</summary>
    public static S.WorksheetExtension? Extension(M.Worksheet sheet)
    {
        if (sheet.SparklineGroups.Count == 0) return null;
        var ext = new S.WorksheetExtension { Uri = Uri };
        ext.AddNamespaceDeclaration("x14", X14Ns);
        var groups = new X14.SparklineGroups();
        groups.AddNamespaceDeclaration("xm", XmNs);
        foreach (var g in sheet.SparklineGroups) groups.AppendChild(Group(g));
        ext.AppendChild(groups);
        return ext;
    }

    private static X14.SparklineGroup Group(M.SparklineGroup g)
    {
        var group = new X14.SparklineGroup();
        if (g.LineWeight > 0) group.LineWeight = g.LineWeight;
        if (g.Type is "column") group.Type = X14.SparklineTypeValues.Column;
        else if (g.Type is "stacked") group.Type = X14.SparklineTypeValues.Stacked;
        else if (g.Type is not ("" or "line")) throw new ArgumentException($"Sparkline type \"{g.Type}\": use line, column or stacked.");
        if (g.ShowHidden) group.DisplayHidden = true;
        if (g.EmptyCells is "zero") group.DisplayEmptyCellsAs = X14.DisplayBlanksAsValues.Zero;
        else if (g.EmptyCells is "span") group.DisplayEmptyCellsAs = X14.DisplayBlanksAsValues.Span;
        else if (g.EmptyCells is not ("" or "gap")) throw new ArgumentException($"Sparkline empty cells \"{g.EmptyCells}\": use gap, zero or span.");
        if (g.Markers) group.Markers = true;
        if (g.High) group.High = true;
        if (g.Low) group.Low = true;
        if (g.First) group.First = true;
        if (g.Last) group.Last = true;
        if (g.Negative) group.Negative = true;
        if (g.ShowAxis) group.DisplayXAxis = true;
        if (g.RightToLeft) group.RightToLeft = true;
        group.MinAxisType = Axis(g.MinAxis);
        group.MaxAxisType = Axis(g.MaxAxis);
        if (g.HasMinValue) group.ManualMin = g.MinValue;
        if (g.HasMaxValue) group.ManualMax = g.MaxValue;
        // CT_SparklineGroup child order.
        group.AppendChild(Color<X14.SeriesColor>(g.Color, "FF376092"));
        group.AppendChild(Color<X14.NegativeColor>(g.NegativeColor, "FFD00000"));
        group.AppendChild(Color<X14.AxisColor>(g.AxisColor, "FF000000"));
        group.AppendChild(Color<X14.MarkersColor>(g.MarkersColor, "FFD00000"));
        group.AppendChild(Color<X14.FirstMarkerColor>(g.FirstColor, "FFD00000"));
        group.AppendChild(Color<X14.LastMarkerColor>(g.LastColor, "FFD00000"));
        group.AppendChild(Color<X14.HighMarkerColor>(g.HighColor, "FFD00000"));
        group.AppendChild(Color<X14.LowMarkerColor>(g.LowColor, "FFD00000"));
        var lines = new X14.Sparklines();
        foreach (var s in g.Sparklines)
        {
            if (s.Location.Length == 0 || s.Data.Length == 0) throw new ArgumentException("A sparkline needs a location cell and a data range.");
            lines.AppendChild(new X14.Sparkline(new XM.Formula(s.Data), new XM.ReferenceSequence(s.Location)));
        }
        group.AppendChild(lines);
        return group;
    }

    private static EnumValue<X14.SparklineAxisMinMaxValues>? Axis(string value) => value switch
    {
        "" or "individual" => null,
        "group" => X14.SparklineAxisMinMaxValues.Group,
        "custom" => X14.SparklineAxisMinMaxValues.Custom,
        _ => throw new ArgumentException($"Sparkline axis \"{value}\": use individual, group or custom."),
    };

    private static T Color<T>(M.Color? color, string fallback) where T : X14.ColorType, new()
    {
        if (color is null) return new T { Rgb = fallback };
        var s = StyleSheetWriter.Color<S.Color>(color);
        var c = new T();
        if (s.Rgb is not null) c.Rgb = s.Rgb.Value;
        if (s.Theme is not null) c.Theme = s.Theme.Value;
        if (s.Tint is not null) c.Tint = s.Tint.Value;
        return c;
    }

    /// <summary>Sparkline groups from a worksheet's extension list.</summary>
    public static IEnumerable<M.SparklineGroup> Read(S.Worksheet ws)
    {
        var groups = ws.GetFirstChild<S.WorksheetExtensionList>()?
            .Elements<S.WorksheetExtension>()
            .Where(e => string.Equals(e.Uri?.Value, Uri, StringComparison.OrdinalIgnoreCase))
            .SelectMany(e => e.Descendants<X14.SparklineGroup>()) ?? [];
        foreach (var group in groups)
        {
            var g = new M.SparklineGroup
            {
                Type = group.Type?.Value == X14.SparklineTypeValues.Column ? "column"
                    : group.Type?.Value == X14.SparklineTypeValues.Stacked ? "stacked" : "line",
                Markers = group.Markers?.Value ?? false,
                High = group.High?.Value ?? false,
                Low = group.Low?.Value ?? false,
                First = group.First?.Value ?? false,
                Last = group.Last?.Value ?? false,
                Negative = group.Negative?.Value ?? false,
                LineWeight = group.LineWeight?.Value ?? 0,
                EmptyCells = group.DisplayEmptyCellsAs?.Value == X14.DisplayBlanksAsValues.Zero ? "zero"
                    : group.DisplayEmptyCellsAs?.Value == X14.DisplayBlanksAsValues.Span ? "span" : "gap",
                ShowAxis = group.DisplayXAxis?.Value ?? false,
                RightToLeft = group.RightToLeft?.Value ?? false,
                ShowHidden = group.DisplayHidden?.Value ?? false,
                MinAxis = AxisName(group.MinAxisType),
                MaxAxis = AxisName(group.MaxAxisType),
            };
            if (group.ManualMin is { } min) g.MinValue = min.Value;
            if (group.ManualMax is { } max) g.MaxValue = max.Value;
            if (ReadColor(group.SeriesColor) is { } series) g.Color = series;
            if (ReadColor(group.NegativeColor) is { } negative) g.NegativeColor = negative;
            if (ReadColor(group.AxisColor) is { } axis) g.AxisColor = axis;
            if (ReadColor(group.MarkersColor) is { } markers) g.MarkersColor = markers;
            if (ReadColor(group.FirstMarkerColor) is { } first) g.FirstColor = first;
            if (ReadColor(group.LastMarkerColor) is { } last) g.LastColor = last;
            if (ReadColor(group.HighMarkerColor) is { } high) g.HighColor = high;
            if (ReadColor(group.LowMarkerColor) is { } low) g.LowColor = low;
            foreach (var s in group.Descendants<X14.Sparkline>())
            {
                var data = s.GetFirstChild<XM.Formula>()?.Text ?? "";
                var location = s.GetFirstChild<XM.ReferenceSequence>()?.Text ?? "";
                if (data.Length > 0 && location.Length > 0) g.Sparklines.Add(new M.Sparkline { Data = data, Location = location });
            }
            yield return g;
        }
    }

    private static string AxisName(EnumValue<X14.SparklineAxisMinMaxValues>? value) =>
        value?.Value == X14.SparklineAxisMinMaxValues.Group ? "group"
        : value?.Value == X14.SparklineAxisMinMaxValues.Custom ? "custom" : "individual";

    private static M.Color? ReadColor(X14.ColorType? c)
    {
        if (c is null) return null;
        if (c.Rgb?.Value is { Length: >= 6 } rgb) return new M.Color { Rgb = rgb[^6..] };
        if (c.Theme?.Value is { } theme)
        {
            var color = new M.Color
            {
                Theme = theme switch
                {
                    0 => M.ThemeColor.Lt1,
                    1 => M.ThemeColor.Dk1,
                    2 => M.ThemeColor.Lt2,
                    3 => M.ThemeColor.Dk2,
                    4 => M.ThemeColor.Accent1,
                    5 => M.ThemeColor.Accent2,
                    6 => M.ThemeColor.Accent3,
                    7 => M.ThemeColor.Accent4,
                    8 => M.ThemeColor.Accent5,
                    9 => M.ThemeColor.Accent6,
                    10 => M.ThemeColor.Hlink,
                    _ => M.ThemeColor.FolHlink,
                },
            };
            // Excel's tint: lighten toward white (positive) or darken toward black (negative).
            if (c.Tint?.Value is { } tint && tint > 0)
            {
                color.LumMod = (int)Math.Round((1 - tint) * 100_000);
                color.LumOff = (int)Math.Round(tint * 100_000);
            }
            else if (c.Tint?.Value is { } dark && dark < 0) color.LumMod = (int)Math.Round((1 + dark) * 100_000);
            return color;
        }
        return null;
    }
}
