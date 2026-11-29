using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using Cs = DocumentFormat.OpenXml.Office2013.Drawing.ChartStyle;
using M = Artiwright.Model.V1;

namespace Artiwright.Engine.Charts;

/// <summary>
/// The chart style (cs:chartStyle) and color style (cs:colorStyle) parts that Office 2016 charts
/// carry next to their chartex part. Each entry of the style says how one part of a chart is drawn,
/// by reference to the theme (line, fill, effect and font slots); the color style cycles through the
/// theme's accents, then darker and lighter variations. Written from the schema, not copied.
/// </summary>
internal static class ChartStyleWriter
{
    private static readonly XNamespace Cs = "http://schemas.microsoft.com/office/drawing/2012/chartStyle";
    private static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";

    /// <summary>The style entries, in schema order.</summary>
    private static readonly string[] Entries =
    [
        "axisTitle", "categoryAxis", "chartArea", "dataLabel", "dataLabelCallout", "dataPoint", "dataPoint3D",
        "dataPointLine", "dataPointMarker", "dataPointMarkerLayout", "dataPointWireframe", "dataTable", "downBar",
        "dropLine", "errorBar", "floor", "gridlineMajor", "gridlineMinor", "hiLoLine", "leaderLine", "legend",
        "plotArea", "plotArea3D", "seriesAxis", "seriesLine", "title", "trendline", "trendlineLabel", "upBar",
        "valueAxis", "wall",
    ];

    public static void Add(ExtendedChartPart chart, M.ChartType type)
    {
        var style = chart.AddNewPart<ChartStylePart>();
        style.ChartStyle = new Cs.ChartStyle(Style(type).ToString(SaveOptions.DisableFormatting));
        var colors = chart.AddNewPart<ChartColorStylePart>();
        colors.ColorStyle = new Cs.ColorStyle(Colors().ToString(SaveOptions.DisableFormatting));
    }

    private static XElement Style(M.ChartType type)
    {
        var root = new XElement(Cs + "chartStyle",
            new XAttribute(XNamespace.Xmlns + "cs", Cs),
            new XAttribute(XNamespace.Xmlns + "a", A),
            new XAttribute("id", 395));
        foreach (var name in Entries)
        {
            root.Add(name == "dataPointMarkerLayout"
                ? new XElement(Cs + name, new XAttribute("symbol", "circle"), new XAttribute("size", 5))
                : Entry(name, type));
        }
        return root;
    }

    /// <summary>One entry: theme references, then explicit shape and text properties where Office's look needs them.</summary>
    private static XElement Entry(string name, M.ChartType type)
    {
        var text = name is "axisTitle" or "categoryAxis" or "dataLabel" or "dataLabelCallout" or "dataTable"
            or "legend" or "seriesAxis" or "title" or "trendlineLabel" or "valueAxis";
        var filled = name is "dataPoint" or "dataPoint3D" or "downBar" or "upBar";
        var lined = name is "dataPointLine" or "dataPointWireframe" or "trendline" or "seriesLine";
        // Points use plain tx1: PowerPoint flips it for contrast on labels inside bars and tiles.
        var pointFont = name.StartsWith("dataPoint", StringComparison.Ordinal);
        var font = new XElement(A + "schemeClr", new XAttribute("val", "tx1"));
        if (!pointFont)
        {
            font.Add(new XElement(A + "lumMod", new XAttribute("val", 65000)), new XElement(A + "lumOff", new XAttribute("val", 35000)));
        }
        var entry = new XElement(Cs + name,
            Reference("lnRef", 0, lined || (name == "dataPoint" && type == M.ChartType.BoxWhisker) ? "auto" : null),
            Reference("fillRef", filled ? 1 : 0, filled ? "auto" : null),
            Reference("effectRef", 0, null),
            new XElement(Cs + "fontRef", new XAttribute("idx", "minor"), font));
        if (name is "gridlineMajor" or "gridlineMinor" or "categoryAxis" or "valueAxis" or "dropLine" or "hiLoLine" or "leaderLine" or "errorBar")
        {
            var axisLine = name is "categoryAxis";
            entry.Add(new XElement(Cs + "spPr",
                new XElement(A + "ln", new XAttribute("w", 9525), new XAttribute("cap", "flat"),
                    axisLine || name.StartsWith("grid", StringComparison.Ordinal) || name is "dropLine" or "hiLoLine" or "leaderLine" or "errorBar"
                        ? Solid("tx1", name is "gridlineMajor" or "gridlineMinor" ? (15000, 85000) : (25000, 75000))
                        : new XElement(A + "noFill"))));
        }
        if (name is "dataPoint" or "dataPoint3D" && type == M.ChartType.BoxWhisker)
        {
            // Boxes and whiskers drawn in the series color (white would hide the whiskers).
            entry.Add(new XElement(Cs + "spPr",
                new XElement(A + "solidFill", new XElement(A + "schemeClr", new XAttribute("val", "phClr"))),
                new XElement(A + "ln", new XElement(A + "solidFill", new XElement(A + "schemeClr", new XAttribute("val", "phClr"))))));
        }
        else if (name is "dataPoint" or "dataPoint3D")
        {
            // Thin borders in the background color keep neighbouring points apart (treemap tiles,
            // sunburst rings, funnel stages, waterfall bars), as in Office.
            entry.Add(new XElement(Cs + "spPr",
                new XElement(A + "ln", new XAttribute("w", 12700),
                    new XElement(A + "solidFill", new XElement(A + "schemeClr", new XAttribute("val", "lt1"))))));
        }
        if (text)
        {
            var size = name == "title" ? 1862 : name == "axisTitle" ? 1330 : 1197;
            entry.Add(new XElement(Cs + "defRPr", new XAttribute("sz", size), new XAttribute("b", name == "title" ? 0 : 0)));
        }
        return entry;
    }

    /// <summary>
    /// A theme reference. "auto" is cs:styleClr: the series' color from the color style's cycle
    /// (how each series or point gets its own accent); anything else is a scheme color.
    /// </summary>
    private static XElement Reference(string kind, int index, string? color)
    {
        var el = new XElement(Cs + kind, new XAttribute("idx", index));
        if (color == "auto")
        {
            el.Add(new XElement(Cs + "styleClr", new XAttribute("val", "auto")));
        }
        else if (color is not null)
        {
            el.Add(new XElement(A + "schemeClr", new XAttribute("val", color)));
        }
        return el;
    }

    private static XElement Solid(string slot, (int Mod, int Off) lum) =>
        new(A + "solidFill", new XElement(A + "schemeClr", new XAttribute("val", slot),
            new XElement(A + "lumMod", new XAttribute("val", lum.Mod)),
            new XElement(A + "lumOff", new XAttribute("val", lum.Off))));

    /// <summary>accent1–6, then each darker (60%), then each lighter (80% + 20%): Office's series cycle.</summary>
    private static XElement Colors() =>
        new(Cs + "colorStyle",
            new XAttribute(XNamespace.Xmlns + "cs", Cs),
            new XAttribute(XNamespace.Xmlns + "a", A),
            new XAttribute("meth", "cycle"),
            new XAttribute("id", 10),
            Enumerable.Range(1, 6).Select(i => new XElement(A + "schemeClr", new XAttribute("val", $"accent{i}"))),
            new XElement(Cs + "variation"),
            new XElement(Cs + "variation", new XElement(A + "lumMod", new XAttribute("val", 60000))),
            new XElement(Cs + "variation",
                new XElement(A + "lumMod", new XAttribute("val", 80000)),
                new XElement(A + "lumOff", new XAttribute("val", 20000))));
}
