using System.Globalization;
using System.Xml.Linq;
using Artiwright.Engine.Common;
using Cx = DocumentFormat.OpenXml.Office2016.Drawing.ChartDrawing;
using M = Artiwright.Model.V1;

namespace Artiwright.Engine.Charts;

/// <summary>
/// Writes the Office 2016 chart types (waterfall, funnel, treemap, sunburst, histogram, pareto, box
/// and whisker) as cx:chartSpace, the chartex part PowerPoint 2016 and later draw natively. Data
/// sits in cx:chartData (formulas into the embedded workbook plus cached values); the series'
/// layoutId picks the chart type and cx:layoutPr holds its settings. Child order follows the schema.
/// </summary>
internal static class ChartExWriter
{
    public const string ChartExNamespace = "http://schemas.microsoft.com/office/drawing/2014/chartex";
    private static readonly XNamespace Ns = ChartExNamespace;
    private static readonly XNamespace ANs = "http://schemas.openxmlformats.org/drawingml/2006/main";
    private static readonly XNamespace RNs = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

    public static bool Handles(M.ChartType type) => type is M.ChartType.Waterfall or M.ChartType.Funnel
        or M.ChartType.Treemap or M.ChartType.Sunburst or M.ChartType.Histogram or M.ChartType.Pareto
        or M.ChartType.BoxWhisker;

    /// <summary>The mc:Choice requirement: funnel charts came after the first set.</summary>
    public static (string Prefix, string Namespace) Requirement(M.ChartType type) => type == M.ChartType.Funnel
        ? ("cx2", "http://schemas.microsoft.com/office/drawing/2015/10/21/chartex")
        : ("cx1", "http://schemas.microsoft.com/office/drawing/2015/9/8/chartex");

    public const string GraphicDataUri = "http://schemas.microsoft.com/office/drawing/2014/chartex";

    /// <summary>
    /// Elements PowerPoint writes and reads as &lt;cx:axisId val="1"/&gt; (a val attribute), where the
    /// Open XML SDK's schema expects element text. PowerPoint removes charts written the SDK's way,
    /// so the validator's findings on these are known false positives (see PackageValidator).
    /// </summary>
    public static readonly string[] ValAttributeElements = ["axisId", "binCount", "binSize"];

    /// <summary>
    /// The chartex part. Charts on slides read an embedded workbook (its relationship id); charts in a
    /// workbook pass null and read the sheet's own cells.
    /// </summary>
    public static Cx.ChartSpace Write(M.Chart chart, ChartData data, string? workbookRelationshipId)
    {
        Check(chart);
        var chartData = new XElement(Ns + "chartData");
        if (workbookRelationshipId is not null)
        {
            chartData.Add(new XElement(Ns + "externalData", new XAttribute(RNs + "id", workbookRelationshipId), new XAttribute(Ns + "autoUpdate", "0")));
        }
        var region = new XElement(Ns + "plotAreaRegion");
        var axes = new List<XElement>();

        switch (chart.Type)
        {
            case M.ChartType.Waterfall:
            {
                chartData.Add(CategoryData(0, chart, data, 0));
                var layout = new XElement(Ns + "layoutPr",
                    new XElement(Ns + "visibility", new XAttribute("connectorLines", Bit(chart.HasConnectorLines ? chart.ConnectorLines : true))));
                if (chart.Subtotals.Count > 0)
                {
                    layout.Add(new XElement(Ns + "subtotals", chart.Subtotals.Distinct().Order().Select(i => new XElement(Ns + "idx", new XAttribute("val", i)))));
                }
                region.Add(Series(chart, 0, data, "waterfall", 0, layout));
                axes.Add(CategoryAxis(0, chart.CategoryAxis, 0.5));
                axes.Add(ValueAxis(1, chart.ValueAxis, gridlines: true));
                break;
            }
            case M.ChartType.Funnel:
                chartData.Add(CategoryData(0, chart, data, 0));
                region.Add(Series(chart, 0, data, "funnel", 0, null));
                axes.Add(CategoryAxis(0, chart.CategoryAxis, 0.06));
                break;
            case M.ChartType.Treemap or M.ChartType.Sunburst:
            {
                chartData.Add(HierarchyData(chart, data));
                XElement? layout = null;
                if (chart.Type == M.ChartType.Treemap)
                {
                    var labels = chart.ParentLabels.Length > 0 ? chart.ParentLabels : "overlapping";
                    if (labels is not ("overlapping" or "banner" or "none"))
                    {
                        throw new ArgumentException($"Parent labels \"{labels}\": use overlapping, banner or none.");
                    }
                    layout = new XElement(Ns + "layoutPr", new XElement(Ns + "parentLabelLayout", new XAttribute("val", labels)));
                }
                region.Add(Series(chart, 0, data, chart.Type == M.ChartType.Treemap ? "treemap" : "sunburst", 0, layout));
                break;
            }
            case M.ChartType.Histogram:
                for (var i = 0; i < chart.Series.Count; i++)
                {
                    chartData.Add(new XElement(Ns + "data", new XAttribute("id", i), NumericDim("val", data.Series[i].Values, chart.Series[i].Values, chart.Series[i].NumberFormat)));
                    region.Add(Series(chart, i, data, "clusteredColumn", i, new XElement(Ns + "layoutPr", Binning(chart))));
                }
                axes.Add(CategoryAxis(0, chart.CategoryAxis, 0));
                axes.Add(ValueAxis(1, chart.ValueAxis, gridlines: true));
                break;
            case M.ChartType.Pareto:
            {
                chartData.Add(CategoryData(0, chart, data, 0));
                var bars = Series(chart, 0, data, "clusteredColumn", 0, new XElement(Ns + "layoutPr", new XElement(Ns + "aggregation")));
                bars.Add(new XElement(Ns + "axisId", new XAttribute("val", 1)));
                region.Add(bars);
                // The cumulative share: a line owned by the bars, on its own 0–100% axis.
                region.Add(new XElement(Ns + "series",
                    new XAttribute("layoutId", "paretoLine"),
                    new XAttribute("ownerIdx", 0),
                    new XAttribute("uniqueId", UniqueId(chart, 1)),
                    new XAttribute("formatIdx", 1),
                    new XElement(Ns + "axisId", new XAttribute("val", 2))));
                axes.Add(CategoryAxis(0, chart.CategoryAxis, 0));
                axes.Add(ValueAxis(1, chart.ValueAxis, gridlines: true));
                axes.Add(new XElement(Ns + "axis", new XAttribute("id", 2),
                    new XElement(Ns + "valScaling", new XAttribute("max", "1"), new XAttribute("min", "0")),
                    new XElement(Ns + "units", new XAttribute("unit", "percentage")),
                    new XElement(Ns + "tickLabels")));
                break;
            }
            case M.ChartType.BoxWhisker:
            {
                var box = chart.BoxWhisker ?? new M.BoxWhiskerOptions();
                var method = box.QuartileMethod.Length > 0 ? box.QuartileMethod : "exclusive";
                if (method is not ("exclusive" or "inclusive"))
                {
                    throw new ArgumentException($"Quartile method \"{method}\": use exclusive or inclusive.");
                }
                for (var i = 0; i < chart.Series.Count; i++)
                {
                    chartData.Add(CategoryData(i, chart, data, i));
                    region.Add(Series(chart, i, data, "boxWhisker", i, new XElement(Ns + "layoutPr",
                        new XElement(Ns + "visibility",
                            new XAttribute("meanLine", Bit(box.MeanLine)),
                            new XAttribute("meanMarker", Bit(box.HasMeanMarkers ? box.MeanMarkers : true)),
                            new XAttribute("nonoutliers", Bit(box.InnerPoints)),
                            new XAttribute("outliers", Bit(box.HasOutliers ? box.Outliers : true))),
                        new XElement(Ns + "statistics", new XAttribute("quartileMethod", method)))));
                }
                axes.Add(CategoryAxis(0, chart.CategoryAxis, 1));
                axes.Add(ValueAxis(1, chart.ValueAxis, gridlines: true));
                break;
            }
            default:
                throw new ArgumentException($"{chart.Type} is not an Office 2016 chart type.");
        }

        var inner = new XElement(Ns + "chart");
        if (chart.Title is { } title)
        {
            inner.Add(new XElement(Ns + "title",
                new XAttribute("pos", "t"), new XAttribute("align", "ctr"), new XAttribute("overlay", Bit(title.Overlay)),
                Text(title.Text)));
        }
        inner.Add(new XElement(Ns + "plotArea", region, axes));
        if (LegendShown(chart))
        {
            var position = (chart.Legend?.Position ?? "") switch
            {
                "t" => "t",
                "l" => "l",
                "r" or "tr" => "r",
                _ => "b",
            };
            inner.Add(new XElement(Ns + "legend",
                new XAttribute("pos", position), new XAttribute("align", "ctr"), new XAttribute("overlay", Bit(chart.Legend?.Overlay ?? false))));
        }

        var space = new XElement(Ns + "chartSpace",
            new XAttribute(XNamespace.Xmlns + "a", ANs),
            new XAttribute(XNamespace.Xmlns + "r", RNs),
            new XAttribute(XNamespace.Xmlns + "cx", Ns),
            chartData,
            inner);
        return new Cx.ChartSpace(space.ToString(SaveOptions.DisableFormatting));
    }

    private static void Check(M.Chart chart)
    {
        if (chart.Series.Count == 0)
        {
            throw new ArgumentException("A chart needs at least one series.");
        }
        var single = chart.Type is M.ChartType.Waterfall or M.ChartType.Funnel or M.ChartType.Treemap
            or M.ChartType.Sunburst or M.ChartType.Pareto;
        if (single && chart.Series.Count > 1)
        {
            throw new ArgumentException($"A {chart.Type.ToString().ToLowerInvariant()} chart has one series; it has {chart.Series.Count}.");
        }
        if (chart.Series.Any(s => s.SecondaryAxis || s.Type != M.ChartType.Unspecified))
        {
            throw new ArgumentException("Combo series (their own type or a secondary axis) need a column, line or area chart.");
        }
    }

    /// <summary>Single-series Office 2016 charts show no legend unless asked for one.</summary>
    private static bool LegendShown(M.Chart chart) => chart.Legend switch
    {
        { Hidden: true } => false,
        not null => true,
        null => chart.Type is M.ChartType.Pareto || (chart.Type == M.ChartType.BoxWhisker && chart.Series.Count > 1),
    };

    // ------------------------------------------------------------------ data

    /// <summary>Categories plus one series' values (waterfall, funnel, pareto, box and whisker).</summary>
    private static XElement CategoryData(int id, M.Chart chart, ChartData data, int series)
    {
        var refs = data.Series[series];
        var labels = Enumerable.Range(0, data.PointCount)
            .Select(p => p < chart.Categories.Count ? chart.Categories[p] : (p + 1).ToString(CultureInfo.InvariantCulture))
            .ToList();
        var s = chart.Series[series];
        return new XElement(Ns + "data", new XAttribute("id", id),
            new XElement(Ns + "strDim", new XAttribute("type", "cat"),
                new XElement(Ns + "f", refs.Categories),
                Level(labels)),
            NumericDim("val", refs.Values, Pad(s.Values, data.PointCount), s.NumberFormat));
    }

    /// <summary>Treemap and sunburst: category levels innermost first, as Office writes them; sizes as values.</summary>
    private static XElement HierarchyData(M.Chart chart, ChartData data)
    {
        var refs = data.Series[0];
        var dim = new XElement(Ns + "strDim", new XAttribute("type", "cat"), new XElement(Ns + "f", refs.Categories));
        for (var l = data.Levels - 1; l >= 0; l--)
        {
            dim.Add(Level(data.Paths.Select(path => path[l]).ToList()));
        }
        var s = chart.Series[0];
        return new XElement(Ns + "data", new XAttribute("id", 0), dim, NumericDim("size", refs.Values, Pad(s.Values, data.PointCount), s.NumberFormat));
    }

    private static XElement Level(List<string> labels)
    {
        var level = new XElement(Ns + "lvl", new XAttribute("ptCount", labels.Count));
        for (var i = 0; i < labels.Count; i++)
        {
            level.Add(new XElement(Ns + "pt", new XAttribute("idx", i), labels[i]));
        }
        return level;
    }

    private static XElement NumericDim(string type, string formula, IEnumerable<double> values, string format)
    {
        var list = values.ToList();
        var level = new XElement(Ns + "lvl",
            new XAttribute("ptCount", list.Count),
            new XAttribute("formatCode", format.Length > 0 ? format : "General"));
        for (var i = 0; i < list.Count; i++)
        {
            if (!double.IsNaN(list[i]))
            {
                level.Add(new XElement(Ns + "pt", new XAttribute("idx", i), ChartData.Number(list[i])));
            }
        }
        return new XElement(Ns + "numDim", new XAttribute("type", type), new XElement(Ns + "f", formula), level);
    }

    private static IEnumerable<double> Pad(IEnumerable<double> values, int count)
    {
        var list = values.ToList();
        return Enumerable.Range(0, count).Select(i => i < list.Count ? list[i] : double.NaN);
    }

    // ------------------------------------------------------------------ series

    private static XElement Series(M.Chart chart, int index, ChartData data, string layout, int dataId, XElement? layoutPr)
    {
        var s = chart.Series[index];
        var series = new XElement(Ns + "series",
            new XAttribute("layoutId", layout),
            new XAttribute("uniqueId", UniqueId(chart, index)),
            new XAttribute("formatIdx", index),
            new XElement(Ns + "tx", new XElement(Ns + "txData",
                new XElement(Ns + "f", data.Series[index].Name),
                new XElement(Ns + "v", ChartData.SeriesName(s, index)))));
        if (Drawing(DrawingMapper.Fill(s.Fill), DrawingMapper.Outline(s.Line)) is { } props)
        {
            series.Add(props);
        }
        foreach (var point in s.Points.OrderBy(p => p.Index))
        {
            if (Drawing(DrawingMapper.Fill(point.Fill), DrawingMapper.Outline(point.Line)) is { } pointProps)
            {
                series.Add(new XElement(Ns + "dataPt", new XAttribute("idx", point.Index), pointProps));
            }
        }
        if ((s.Labels ?? chart.Labels ?? DefaultLabels(chart.Type)) is { } labels)
        {
            // Values without a format of their own read like the value axis ("$0.9M", not 865686.24).
            if (labels.NumberFormat.Length == 0 && s.NumberFormat.Length == 0
                && chart.ValueAxis?.NumberFormat is { Length: > 0 } axisFormat)
            {
                labels = labels.Clone();
                labels.NumberFormat = axisFormat;
            }
            series.Add(DataLabels(labels));
        }
        series.Add(new XElement(Ns + "dataId", new XAttribute("val", dataId)));
        if (layoutPr is not null)
        {
            series.Add(layoutPr);
        }
        return series;
    }

    /// <summary>cx:spPr from DrawingML fill and outline (null when neither is set).</summary>
    private static XElement? Drawing(DocumentFormat.OpenXml.OpenXmlElement? fill, DocumentFormat.OpenXml.OpenXmlElement? outline)
    {
        if (fill is null && outline is null)
        {
            return null;
        }
        var props = new XElement(Ns + "spPr");
        foreach (var el in new[] { fill, outline })
        {
            if (el is not null)
            {
                props.Add(XElement.Parse(el.OuterXml));
            }
        }
        return props;
    }

    /// <summary>Office's defaults: values on waterfall and funnel bars, names on treemap and sunburst tiles.</summary>
    private static M.DataLabels? DefaultLabels(M.ChartType type) => type switch
    {
        M.ChartType.Waterfall => new M.DataLabels { ShowValue = true, Position = "outEnd" },
        M.ChartType.Funnel => new M.DataLabels { ShowValue = true, Position = "ctr" },
        M.ChartType.Treemap => new M.DataLabels { ShowCategory = true, Position = "inEnd" },
        M.ChartType.Sunburst => new M.DataLabels { ShowCategory = true, Position = "ctr" },
        _ => null,
    };

    private static XElement DataLabels(M.DataLabels l)
    {
        var position = l.Position.Length > 0 ? l.Position : "outEnd";
        if (position is not ("bestFit" or "b" or "ctr" or "inBase" or "inEnd" or "l" or "outEnd" or "r" or "t"))
        {
            throw new ArgumentException($"Data label position \"{position}\" is not one of bestFit, b, ctr, inBase, inEnd, l, outEnd, r, t.");
        }
        var el = new XElement(Ns + "dataLabels", new XAttribute("pos", position));
        if (l.NumberFormat.Length > 0)
        {
            el.Add(new XElement(Ns + "numFmt", new XAttribute("formatCode", l.NumberFormat), new XAttribute("sourceLinked", "0")));
        }
        // Labels on a bar or tile are white; PowerPoint's automatic contrast picks yellow on the
        // theme accents. Labels beside a bar keep the chart's text color.
        if (position is "ctr" or "inEnd" or "inBase")
        {
            el.Add(new XElement(Ns + "txPr",
                new XElement(ANs + "bodyPr"),
                new XElement(ANs + "lstStyle"),
                new XElement(ANs + "p",
                    new XElement(ANs + "pPr", new XElement(ANs + "defRPr",
                        new XElement(ANs + "solidFill", new XElement(ANs + "schemeClr", new XAttribute("val", "bg1"))))),
                    new XElement(ANs + "endParaRPr", new XAttribute("lang", "en-US"),
                        new XElement(ANs + "solidFill", new XElement(ANs + "schemeClr", new XAttribute("val", "bg1")))))));
        }
        el.Add(new XElement(Ns + "visibility",
            new XAttribute("seriesName", Bit(l.ShowSeries)),
            new XAttribute("categoryName", Bit(l.ShowCategory)),
            new XAttribute("value", Bit(l.ShowValue || l.ShowPercent))));
        if (l.Separator.Length > 0)
        {
            el.Add(new XElement(Ns + "separator", l.Separator));
        }
        return el;
    }

    private static XElement Binning(M.Chart chart)
    {
        var binning = new XElement(Ns + "binning", new XAttribute("intervalClosed", "r"));
        if (chart.HasBinSize)
        {
            if (chart.BinSize <= 0)
            {
                throw new ArgumentException("Bin size must be more than 0.");
            }
            binning.Add(new XElement(Ns + "binSize", new XAttribute("val", ChartData.Number(chart.BinSize))));
        }
        else if (chart.HasBinCount)
        {
            binning.Add(new XElement(Ns + "binCount", new XAttribute("val", Math.Max(1, chart.BinCount))));
        }
        return binning;
    }

    // ------------------------------------------------------------------ axes and text

    private static XElement CategoryAxis(int id, M.ChartAxis? axis, double gapWidth)
    {
        var el = new XElement(Ns + "axis", new XAttribute("id", id));
        if (axis?.Hidden == true)
        {
            el.Add(new XAttribute("hidden", "1"));
        }
        el.Add(new XElement(Ns + "catScaling", new XAttribute("gapWidth", ChartData.Number(gapWidth))));
        if (axis?.Title is { } title)
        {
            el.Add(new XElement(Ns + "title", Text(title.Text)));
        }
        el.Add(new XElement(Ns + "tickLabels"));
        return el;
    }

    private static XElement ValueAxis(int id, M.ChartAxis? axis, bool gridlines)
    {
        var el = new XElement(Ns + "axis", new XAttribute("id", id));
        if (axis?.Hidden == true)
        {
            el.Add(new XAttribute("hidden", "1"));
        }
        var scaling = new XElement(Ns + "valScaling");
        if (axis?.HasMax == true)
        {
            scaling.Add(new XAttribute("max", ChartData.Number(axis.Max)));
        }
        if (axis?.HasMin == true)
        {
            scaling.Add(new XAttribute("min", ChartData.Number(axis.Min)));
        }
        if (axis?.HasMajorUnit == true)
        {
            scaling.Add(new XAttribute("majorUnit", ChartData.Number(axis.MajorUnit)));
        }
        el.Add(scaling);
        if (axis?.Title is { } title)
        {
            el.Add(new XElement(Ns + "title", Text(title.Text)));
        }
        if (axis is null ? gridlines : axis.MajorGridlines)
        {
            el.Add(new XElement(Ns + "majorGridlines"));
        }
        el.Add(new XElement(Ns + "tickLabels"));
        if (axis?.NumberFormat is { Length: > 0 } format)
        {
            el.Add(new XElement(Ns + "numFmt", new XAttribute("formatCode", format), new XAttribute("sourceLinked", "0")));
        }
        return el;
    }

    private static XElement Text(string text) =>
        new(Ns + "tx", new XElement(Ns + "txData", new XElement(Ns + "v", text)));

    private static string Bit(bool value) => value ? "1" : "0";

    /// <summary>A stable series id, as Office writes on every chartex series: same chart, same ids.</summary>
    private static string UniqueId(M.Chart chart, int index)
    {
        var seed = System.Text.Encoding.UTF8.GetBytes($"{chart.Type}:{index}:{(chart.Series.Count > index ? chart.Series[index].Name : "line")}");
        var hash = System.Security.Cryptography.SHA256.HashData(seed);
        return new Guid(hash.AsSpan(0, 16)).ToString("B").ToUpperInvariant();
    }
}
