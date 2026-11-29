using System.Globalization;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using M = Artiwright.Model.V1;

namespace Artiwright.Engine.Charts;

/// <summary>
/// Reads an Office 2016 chart (chartex part) into the model: type, title, legend, series names,
/// options and any cached values, plus the cell ranges it reads. Excel saves these charts without
/// cached values, referring to cells through hidden "_xlchart.v1.N" names, so the ranges are
/// resolved through the workbook's names and the values come from the cells.
/// </summary>
public static class ChartExReader
{
    private static readonly XNamespace Ns = "http://schemas.microsoft.com/office/drawing/2014/chartex";
    private static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";

    public sealed record Result(M.Chart Chart, string Categories, List<M.SeriesSource> Series);

    public static Result? Read(ExtendedChartPart part, Func<string, string> resolve)
    {
        XDocument doc;
        using (var stream = part.GetStream(FileMode.Open, FileAccess.Read))
        {
            doc = XDocument.Load(stream);
        }
        var space = doc.Root;
        var chartElement = space?.Element(Ns + "chart");
        var region = chartElement?.Element(Ns + "plotArea")?.Element(Ns + "plotAreaRegion");
        if (space is null || chartElement is null || region is null) return null;
        var series = region.Elements(Ns + "series").ToList();
        var main = series.FirstOrDefault(s => (string?)s.Attribute("layoutId") != "paretoLine");
        if (main is null) return null;
        var layouts = series.Select(s => (string?)s.Attribute("layoutId") ?? "").ToList();
        var type = (string?)main.Attribute("layoutId") switch
        {
            "waterfall" => M.ChartType.Waterfall,
            "funnel" => M.ChartType.Funnel,
            "treemap" => M.ChartType.Treemap,
            "sunburst" => M.ChartType.Sunburst,
            "boxWhisker" => M.ChartType.BoxWhisker,
            "clusteredColumn" when layouts.Contains("paretoLine") => M.ChartType.Pareto,
            "clusteredColumn" => M.ChartType.Histogram,
            _ => M.ChartType.Unspecified,
        };
        if (type == M.ChartType.Unspecified) return null;

        var chart = new M.Chart { Type = type };
        if (chartElement.Element(Ns + "title") is { } title)
        {
            chart.Title = new M.ChartTitle { Text = Text(title.Element(Ns + "tx")) };
        }
        var legend = chartElement.Element(Ns + "legend");
        chart.Legend = new M.ChartLegend { Hidden = legend is null };
        if ((string?)legend?.Attribute("pos") is { } pos) chart.Legend.Position = pos;

        // Data blocks by id: the category dimension (levels innermost first) and the numbers.
        var data = space.Element(Ns + "chartData")?.Elements(Ns + "data")
            .ToDictionary(d => (string?)d.Attribute("id") ?? "0") ?? [];
        var categories = "";
        var sources = new List<M.SeriesSource>();
        foreach (var s in series.Where(s => (string?)s.Attribute("layoutId") != "paretoLine"))
        {
            var id = (string?)s.Element(Ns + "dataId")?.Attribute("val") ?? "0";
            if (!data.TryGetValue(id, out var block)) continue;
            var cat = block.Element(Ns + "strDim") ?? block.Elements(Ns + "numDim").FirstOrDefault(d => (string?)d.Attribute("type") == "cat");
            var values = block.Elements(Ns + "numDim").FirstOrDefault(d => (string?)d.Attribute("type") is "val" or "size");
            var item = new M.ChartSeries { Name = Text(s.Element(Ns + "tx")) };
            if (values is not null)
            {
                var level = values.Element(Ns + "lvl");
                var count = (int?)level?.Attribute("ptCount") ?? 0;
                var points = new double[count];
                Array.Fill(points, double.NaN);
                foreach (var pt in level?.Elements(Ns + "pt") ?? [])
                {
                    if ((int?)pt.Attribute("idx") is { } idx && idx < count && double.TryParse(pt.Value, NumberStyles.Float, CultureInfo.InvariantCulture, out var v)) points[idx] = v;
                }
                item.Values.AddRange(points);
                if ((string?)level?.Attribute("formatCode") is { } format && format != "General") item.NumberFormat = format;
            }
            chart.Series.Add(item);
            var source = new M.SeriesSource
            {
                Values = resolve(values?.Element(Ns + "f")?.Value ?? ""),
                Name = resolve(s.Element(Ns + "tx")?.Element(Ns + "txData")?.Element(Ns + "f")?.Value ?? ""),
            };
            sources.Add(source);
            if (categories.Length == 0 && cat is not null)
            {
                categories = resolve(cat.Element(Ns + "f")?.Value ?? "");
                var levels = cat.Elements(Ns + "lvl").Select(l => l.Elements(Ns + "pt").ToDictionary(p => (int?)p.Attribute("idx") ?? 0, p => p.Value)).ToList();
                var n = (int?)cat.Element(Ns + "lvl")?.Attribute("ptCount") ?? 0;
                if (type is M.ChartType.Treemap or M.ChartType.Sunburst && levels.Count > 0)
                {
                    for (var i = 0; i < n; i++)
                    {
                        var path = new M.ChartCategoryPath();
                        // Stored innermost first; the model keeps the outermost level first.
                        for (var l = levels.Count - 1; l >= 0; l--) path.Levels.Add(levels[l].GetValueOrDefault(i, ""));
                        chart.CategoryPaths.Add(path);
                    }
                }
                else if (levels.Count > 0)
                {
                    for (var i = 0; i < n; i++) chart.Categories.Add(levels[0].GetValueOrDefault(i, ""));
                }
            }
            var layout = s.Element(Ns + "layoutPr");
            if (type == M.ChartType.Waterfall)
            {
                chart.Subtotals.AddRange(layout?.Element(Ns + "subtotals")?.Elements(Ns + "idx").Select(i => (uint?)i.Attribute("val") ?? 0) ?? []);
                if ((string?)layout?.Element(Ns + "visibility")?.Attribute("connectorLines") is { } lines) chart.ConnectorLines = lines is "1" or "true";
            }
            if (type == M.ChartType.Treemap && (string?)layout?.Element(Ns + "parentLabelLayout")?.Attribute("val") is { } labels) chart.ParentLabels = labels;
            if (type == M.ChartType.Histogram && layout?.Element(Ns + "binning") is { } binning)
            {
                if (Number(binning.Element(Ns + "binCount")) is { } bins) chart.BinCount = (uint)bins;
                if (Number(binning.Element(Ns + "binSize")) is { } size) chart.BinSize = size;
            }
            if (type == M.ChartType.BoxWhisker && layout is not null)
            {
                var box = chart.BoxWhisker ??= new M.BoxWhiskerOptions();
                if ((string?)layout.Element(Ns + "statistics")?.Attribute("quartileMethod") is { } method) box.QuartileMethod = method;
                if (layout.Element(Ns + "visibility") is { } visibility)
                {
                    box.MeanLine = (string?)visibility.Attribute("meanLine") is "1" or "true";
                    box.MeanMarkers = (string?)visibility.Attribute("meanMarker") is not ("0" or "false");
                    box.Outliers = (string?)visibility.Attribute("outliers") is not ("0" or "false");
                    box.InnerPoints = (string?)visibility.Attribute("nonoutliers") is "1" or "true";
                }
            }
        }
        return new Result(chart, categories, sources);
    }

    /// <summary>A number written as val="…" (Office's form) or as element text.</summary>
    private static double? Number(XElement? e)
    {
        var text = (string?)e?.Attribute("val") ?? e?.Value;
        return double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var v) ? v : null;
    }

    /// <summary>Text of a cx:tx: its cached value, or the runs of rich text.</summary>
    private static string Text(XElement? tx)
    {
        if (tx is null) return "";
        if (tx.Element(Ns + "txData")?.Element(Ns + "v")?.Value is { } v) return v;
        return string.Join("\n", tx.Descendants(A + "p").Select(p => string.Concat(p.Descendants(A + "t").Select(t => t.Value))));
    }
}
