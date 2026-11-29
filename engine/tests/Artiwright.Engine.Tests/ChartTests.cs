using System.Globalization;
using System.Text.RegularExpressions;
using DocumentFormat.OpenXml.Packaging;
using Google.Protobuf;
using Artiwright.Engine.Pptx.Write;
using Artiwright.Engine.Validation;
using C = DocumentFormat.OpenXml.Drawing.Charts;
using M = Artiwright.Model.V1;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace Artiwright.Engine.Tests;

/// <summary>Native charts: every type validates, and every cache matches its embedded workbook.</summary>
public partial class ChartTests
{
    private const long Px = 9525;

    private static M.ChartSeries Series(string name, params double[] values)
    {
        var s = new M.ChartSeries { Name = name };
        s.Values.AddRange(values);
        return s;
    }

    private static M.Chart Chart(M.ChartType type, params M.ChartSeries[] series)
    {
        var chart = new M.Chart { Type = type };
        chart.Categories.AddRange(["Q1", "Q2", "Q3", "Q4"]);
        chart.Series.AddRange(series);
        return chart;
    }

    /// <summary>Every chart type, with the variants and options that change the XML.</summary>
    public static IEnumerable<M.Chart> Gallery()
    {
        yield return Chart(M.ChartType.Column, Series("North", 12, 15, 11, 18), Series("South", 8, 9, 13, 10));
        var stacked = Chart(M.ChartType.Bar, Series("A", 1, 2, 3, 4), Series("B", 4, 3, 2, 1));
        stacked.Grouping = M.ChartGrouping.PercentStacked;
        stacked.Title = new M.ChartTitle { Text = "Share by quarter" };
        stacked.Labels = new M.DataLabels { ShowValue = true, Position = "ctr", NumberFormat = "0" };
        yield return stacked;
        var line = Chart(M.ChartType.Line, Series("Revenue", 3, double.NaN, 5, 7), Series("Cost", 2, 2.5, 3, 3.2));
        line.Series[0].Smooth = true;
        line.Series[1].Marker = new M.ChartMarker { Symbol = "diamond", Size = 7 };
        line.Series[0].Trendlines.Add(new M.Trendline { Type = "linear", DisplayEquation = true });
        line.ValueAxis = new M.ChartAxis { Min = 0, Max = 10, MajorUnit = 2, MajorGridlines = true, NumberFormat = "$#,##0", Title = new M.ChartTitle { Text = "USD m" } };
        line.BlanksAs = "span";
        yield return line;
        var area = Chart(M.ChartType.Area, Series("A", 1, 3, 2, 4), Series("B", 2, 1, 3, 2));
        area.Grouping = M.ChartGrouping.Stacked;
        area.Legend = new M.ChartLegend { Position = "r" };
        yield return area;
        var pie = Chart(M.ChartType.Pie, Series("Mix", 45, 25, 20, 10));
        pie.Series[0].Labels = new M.DataLabels { ShowPercent = true, ShowCategory = true, Position = "outEnd", Separator = "\n" };
        pie.Series[0].Points.Add(new M.DataPointFormat { Index = 0, Explosion = 10 });
        yield return pie;
        var doughnut = Chart(M.ChartType.Doughnut, Series("Mix", 45, 25, 20, 10));
        doughnut.HoleSize = 60;
        doughnut.FirstSliceAngle = 90;
        yield return doughnut;
        var scatter = new M.Chart { Type = M.ChartType.Scatter };
        var xy = Series("Samples", 2.1, 3.9, 6.2, 7.8, 10.1);
        xy.XValues.AddRange([1, 2, 3, 4, 5]);
        xy.Trendlines.Add(new M.Trendline { Type = "poly", Order = 2, DisplayRSquared = true });
        xy.ErrorBars.Add(new M.ErrorBars { Direction = "y", BarType = "both", ValueType = "percentage", Value = 10 });
        scatter.Series.Add(xy);
        scatter.CategoryAxis = new M.ChartAxis { Title = new M.ChartTitle { Text = "Week" } };
        yield return scatter;
        var bubble = new M.Chart { Type = M.ChartType.Bubble };
        var b = Series("Deals", 10, 20, 15);
        b.XValues.AddRange([1, 2, 3]);
        b.Sizes.AddRange([5, 12, 8]);
        bubble.Series.Add(b);
        yield return bubble;
        var radar = Chart(M.ChartType.Radar, Series("Team A", 4, 3, 5, 2), Series("Team B", 3, 4, 2, 5));
        radar.RadarStyle = "filled";
        yield return radar;
        var stock = Chart(M.ChartType.Stock, Series("Open", 10, 12, 11, 13), Series("High", 14, 15, 13, 16), Series("Low", 9, 10, 9, 12), Series("Close", 12, 11, 12, 15));
        stock.UpDownBars = true;
        stock.HighLowLines = true;
        yield return stock;
        yield return Combo();
    }

    /// <summary>Revenue columns with a margin line on the secondary axis.</summary>
    private static M.Chart Combo()
    {
        var combo = Chart(M.ChartType.Column, Series("Revenue", 74, 78, 82, 87), Series("Margin", 0.68, 0.69, 0.7, 0.71));
        combo.Series[1].Type = M.ChartType.Line;
        combo.Series[1].SecondaryAxis = true;
        combo.Series[1].NumberFormat = "0%";
        combo.SecondaryValueAxis = new M.ChartAxis { Min = 0.6, Max = 0.75, NumberFormat = "0%", Title = new M.ChartTitle { Text = "Margin" } };
        return combo;
    }

    [Fact]
    public void ComboChartsWriteAGroupPerTypeAndASecondaryAxis()
    {
        using var doc = PresentationDocument.Open(new MemoryStream(Write([Combo()])), false);
        var plot = doc.PresentationPart!.SlideParts.Single().ChartParts.Single().ChartSpace!.Descendants<C.PlotArea>().Single();
        var bars = plot.GetFirstChild<C.BarChart>()!;
        var line = plot.GetFirstChild<C.LineChart>()!;
        // Bars first, so the line draws on top; each series keeps its index in the whole chart.
        Assert.True(plot.ChildElements.ToList().IndexOf(bars) < plot.ChildElements.ToList().IndexOf(line));
        Assert.Equal([0U], bars.Elements<C.BarChartSeries>().Select(s => s.Index!.Val!.Value));
        Assert.Equal([1U], line.Elements<C.LineChartSeries>().Select(s => s.Index!.Val!.Value));
        Assert.Equal([111_111_111U, 222_222_222U], bars.Elements<C.AxisId>().Select(a => a.Val!.Value));
        Assert.Equal([333_333_333U, 444_444_444U], line.Elements<C.AxisId>().Select(a => a.Val!.Value));
        // The secondary pair: a hidden category axis and a value axis on the right that crosses at the maximum.
        var categories = plot.Elements<C.CategoryAxis>().ToList();
        Assert.Equal(2, categories.Count);
        Assert.True(categories[1].GetFirstChild<C.Delete>()!.Val!.Value);
        var secondary = plot.Elements<C.ValueAxis>().Single(a => a.AxisId!.Val!.Value == 444_444_444U);
        Assert.Equal(C.AxisPositionValues.Right, secondary.AxisPosition!.Val!.Value);
        Assert.Equal(C.CrossesValues.Maximum, secondary.GetFirstChild<C.Crosses>()!.Val!.Value);
        Assert.Null(secondary.GetFirstChild<C.MajorGridlines>());
    }

    [Fact]
    public void RejectsComboSeriesOutsideColumnLineAndAreaCharts()
    {
        var pie = Chart(M.ChartType.Pie, Series("Mix", 45, 25, 20, 10), Series("Other", 1, 2, 3, 4));
        pie.Series[1].Type = M.ChartType.Line;
        var e = Assert.ThrowsAny<Exception>(() => Write([pie]));
        Assert.Contains("combo", e.ToString());
        var bubbles = Chart(M.ChartType.Column, Series("A", 1, 2));
        bubbles.Series[0].Type = M.ChartType.Bubble;
        Assert.Contains("column, line or area series", Assert.ThrowsAny<Exception>(() => Write([bubbles])).ToString());
    }

    internal static byte[] Write(IEnumerable<M.Chart> charts)
    {
        var presentation = new M.Presentation();
        var i = 0;
        foreach (var chart in charts)
        {
            var slide = new M.Slide { CreationId = $"s{i}" };
            slide.Elements.Add(new M.Element
            {
                CreationId = $"c{i}",
                Name = $"chart-{i}",
                Frame = new M.Rect { X = 80 * Px, Y = 60 * Px, Width = 800 * Px, Height = 500 * Px },
                Chart = chart,
            });
            presentation.Slides.Add(slide);
            i++;
        }
        return PptxWriter.Write(new M.Document { Presentation = presentation }.ToByteArray());
    }

    [Fact]
    public void EveryChartTypeValidates()
    {
        var bytes = Write(Gallery());
        // ARTIWRIGHT_OUT=dir writes the gallery for a look in PowerPoint or LibreOffice.
        if (Environment.GetEnvironmentVariable("ARTIWRIGHT_OUT") is { Length: > 0 } dir)
        {
            File.WriteAllBytes(Path.Combine(dir, "chart-gallery.pptx"), bytes);
        }
        var report = PackageValidator.Validate(bytes, DocumentKind.Presentation);
        Assert.True(report.Valid, string.Join("\n", report.Issues.Select(i => $"{i.Code} {i.Part} {i.Path}: {i.Message}")));
    }

    [Fact]
    public void WritesOneChartPartWithAnEmbeddedWorkbookPerChart()
    {
        using var doc = PresentationDocument.Open(new MemoryStream(Write(Gallery())), false);
        var slides = doc.PresentationPart!.SlideParts.ToList();
        Assert.Equal(Gallery().Count(), slides.Count);
        foreach (var slide in slides)
        {
            var chart = Assert.Single(slide.ChartParts);
            Assert.Single(chart.EmbeddedPackagePart is null ? [] : new[] { chart.EmbeddedPackagePart });
            var external = chart.ChartSpace!.GetFirstChild<C.ExternalData>();
            Assert.Equal(chart.GetIdOfPart(chart.EmbeddedPackagePart!), external!.Id!.Value);
        }
    }

    [Fact]
    public void CachesMatchTheEmbeddedWorkbookCellForCell()
    {
        using var doc = PresentationDocument.Open(new MemoryStream(Write(Gallery())), false);
        var checkedRefs = 0;
        foreach (var chartPart in doc.PresentationPart!.SlideParts.SelectMany(s => s.ChartParts))
        {
            var cells = ReadCells(chartPart.EmbeddedPackagePart!);
            foreach (var numRef in chartPart.ChartSpace!.Descendants<C.NumberReference>())
            {
                var addresses = Expand(numRef.Formula!.Text);
                var points = numRef.NumberingCache!.Elements<C.NumericPoint>().ToDictionary(p => (int)p.Index!.Value, p => p.NumericValue!.Text);
                Assert.Equal(addresses.Count, (int)numRef.NumberingCache.PointCount!.Val!.Value);
                for (var i = 0; i < addresses.Count; i++)
                {
                    cells.TryGetValue(addresses[i], out var cell);
                    points.TryGetValue(i, out var cached);
                    Assert.Equal(cell, cached);
                }
                checkedRefs++;
            }
            foreach (var strRef in chartPart.ChartSpace.Descendants<C.StringReference>())
            {
                var addresses = Expand(strRef.Formula!.Text);
                var points = strRef.StringCache!.Elements<C.StringPoint>().ToDictionary(p => (int)p.Index!.Value, p => p.NumericValue!.Text);
                for (var i = 0; i < addresses.Count; i++)
                {
                    Assert.Equal(cells[addresses[i]], points[i]);
                }
                checkedRefs++;
            }
        }
        Assert.True(checkedRefs > 40, $"only {checkedRefs} references checked");
    }

    [Fact]
    public void LeavesBlankPointsOutOfCacheAndSheet()
    {
        using var doc = PresentationDocument.Open(new MemoryStream(Write([Gallery().ElementAt(2)])), false);
        var chart = doc.PresentationPart!.SlideParts.Single().ChartParts.Single();
        var revenue = chart.ChartSpace!.Descendants<C.LineChartSeries>().First().GetFirstChild<C.Values>()!.NumberReference!;
        Assert.Equal(4U, revenue.NumberingCache!.PointCount!.Val!.Value);
        Assert.Equal(new uint[] { 0, 2, 3 }, revenue.NumberingCache.Elements<C.NumericPoint>().Select(p => p.Index!.Value));
        Assert.False(ReadCells(chart.EmbeddedPackagePart!).ContainsKey("B3"));
    }

    [Fact]
    public void OnlyAxisLabelsUseAutomaticRotation()
    {
        using var doc = PresentationDocument.Open(new MemoryStream(Write(Gallery())), false);
        foreach (var chart in doc.PresentationPart!.SlideParts.SelectMany(s => s.ChartParts))
        {
            foreach (var body in chart.ChartSpace!.Descendants<DocumentFormat.OpenXml.Drawing.BodyProperties>())
            {
                var onAxis = body.Ancestors<C.CategoryAxis>().Any() || body.Ancestors<C.ValueAxis>().Any();
                var inAxisTitle = body.Ancestors<C.Title>().Any();
                if (body.Rotation?.Value == -60_000_000)
                {
                    Assert.True(onAxis && !inAxisTitle, "rot=-60000000 outside axis labels");
                }
            }
            // PowerPoint repairs bubble charts with a chart-level bubble3D.
            Assert.Empty(chart.ChartSpace.Descendants<C.BubbleChart>().SelectMany(b => b.Elements<C.Bubble3D>()));
        }
    }

    [Fact]
    public void RejectsChartsWithoutSeriesOrWithWrongStockSeries()
    {
        Assert.Throws<ArgumentException>(() => Write([new M.Chart { Type = M.ChartType.Column }]));
        Assert.Throws<ArgumentException>(() => Write([Chart(M.ChartType.Stock, Series("High", 1), Series("Low", 1))]));
    }

    /// <summary>Cell address → text or number (invariant) from the embedded workbook's first sheet.</summary>
    private static Dictionary<string, string> ReadCells(EmbeddedPackagePart part)
    {
        using var stream = part.GetStream();
        using var copy = new MemoryStream();
        stream.CopyTo(copy);
        using var xlsx = SpreadsheetDocument.Open(new MemoryStream(copy.ToArray()), false);
        var sheet = xlsx.WorkbookPart!.WorksheetParts.Single().Worksheet!;
        return sheet.Descendants<S.Cell>().ToDictionary(
            c => c.CellReference!.Value!,
            c => c.DataType?.Value == S.CellValues.InlineString ? c.InlineString!.InnerText : c.CellValue!.Text);
    }

    [GeneratedRegex(@"^Sheet1!\$([A-Z]+)\$(\d+)(?::\$([A-Z]+)\$(\d+))?$")]
    private static partial Regex RangePattern();

    private static List<string> Expand(string formula)
    {
        var m = RangePattern().Match(formula);
        Assert.True(m.Success, formula);
        var col = m.Groups[1].Value;
        var first = int.Parse(m.Groups[2].Value, CultureInfo.InvariantCulture);
        var last = m.Groups[4].Success ? int.Parse(m.Groups[4].Value, CultureInfo.InvariantCulture) : first;
        Assert.True(!m.Groups[3].Success || m.Groups[3].Value == col, formula);
        return Enumerable.Range(first, last - first + 1).Select(r => $"{col}{r}").ToList();
    }
}
