using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using Google.Protobuf;
using Artiwright.Engine.Validation;
using Xunit;
using M = Artiwright.Model.V1;

namespace Artiwright.Engine.Tests;

public class ChartExTests
{
    private static M.ChartSeries Series(string name, params double[] values)
    {
        var s = new M.ChartSeries { Name = name };
        s.Values.AddRange(values);
        return s;
    }

    private static M.Chart Chart(M.ChartType type, string[] categories, params M.ChartSeries[] series)
    {
        var chart = new M.Chart { Type = type, Title = new M.ChartTitle { Text = type.ToString() } };
        chart.Categories.AddRange(categories);
        chart.Series.AddRange(series);
        return chart;
    }

    /// <summary>One chart of every Office 2016 type.</summary>
    public static IEnumerable<M.Chart> Gallery()
    {
        var waterfall = Chart(M.ChartType.Waterfall, ["Q2 revenue", "New logos", "Expansion", "Churn", "Q3 revenue"], Series("Revenue ($M)", 82, 6.1, 3.4, -4.5, 87));
        waterfall.Subtotals.AddRange([0, 4]);
        waterfall.Series[0].Labels = new M.DataLabels { ShowValue = true, NumberFormat = "0.0" };
        yield return waterfall;
        yield return Chart(M.ChartType.Funnel, ["Leads", "Qualified", "Proposal", "Won"], Series("Deals", 1200, 480, 160, 52));
        var treemap = Chart(M.ChartType.Treemap, [], Series("ARR ($M)", 24, 12, 9, 6, 4));
        foreach (var path in new[] { new[] { "Enterprise", "North America" }, ["Enterprise", "EMEA"], ["Mid-market", "North America"], ["Mid-market", "EMEA"], ["SMB"] })
        {
            var p = new M.ChartCategoryPath();
            p.Levels.AddRange(path);
            treemap.CategoryPaths.Add(p);
        }
        yield return treemap;
        var sunburst = treemap.Clone();
        sunburst.Type = M.ChartType.Sunburst;
        sunburst.Title.Text = "Sunburst";
        yield return sunburst;
        var histogram = Chart(M.ChartType.Histogram, [], Series("Deal size ($k)", 12, 18, 22, 25, 31, 33, 38, 41, 47, 52, 58, 75, 90));
        histogram.BinCount = 5;
        yield return histogram;
        yield return Chart(M.ChartType.Pareto, ["Billing", "Login", "Export", "Search", "Other"], Series("Tickets", 120, 85, 40, 22, 9));
        var box = Chart(M.ChartType.BoxWhisker, ["A", "A", "A", "A", "A", "B", "B", "B", "B", "B"], Series("Cycle time (days)", 12, 15, 18, 22, 40, 9, 11, 14, 16, 19));
        box.BoxWhisker = new M.BoxWhiskerOptions { MeanLine = true };
        yield return box;
    }

    [Fact]
    public void EveryOffice2016ChartValidates()
    {
        var bytes = ChartTests.Write(Gallery());
        if (Environment.GetEnvironmentVariable("ARTIWRIGHT_OUT") is { Length: > 0 } dir)
        {
            File.WriteAllBytes(Path.Combine(dir, "chartex-gallery.pptx"), bytes);
        }
        var report = PackageValidator.Validate(bytes, DocumentKind.Presentation);
        Assert.True(report.Valid, string.Join("\n", report.Issues.Select(i => $"{i.Code} {i.Part} {i.Path}: {i.Message}")));
    }

    /// <summary>ARTIWRIGHT_OUT=dir ARTIWRIGHT_CHARTEX=Waterfall,Funnel writes those types, one file each and together.</summary>
    [Fact]
    public void WritesChosenTypesForAPowerPointCheck()
    {
        if (Environment.GetEnvironmentVariable("ARTIWRIGHT_OUT") is not { Length: > 0 } dir
            || Environment.GetEnvironmentVariable("ARTIWRIGHT_CHARTEX") is not { Length: > 0 } list)
        {
            return;
        }
        var wanted = list.Split(',', StringSplitOptions.TrimEntries | StringSplitOptions.RemoveEmptyEntries).ToHashSet(StringComparer.OrdinalIgnoreCase);
        var charts = Gallery().Where(c => wanted.Contains(c.Type.ToString())).ToList();
        foreach (var chart in charts)
        {
            File.WriteAllBytes(Path.Combine(dir, $"chartex-{chart.Type.ToString().ToLowerInvariant()}.pptx"), ChartTests.Write([chart]));
        }
        File.WriteAllBytes(Path.Combine(dir, "chartex-chosen.pptx"), ChartTests.Write(charts));
    }

    [Fact]
    public void WritesAChartExPartBehindAlternateContent()
    {
        using var doc = PresentationDocument.Open(new MemoryStream(ChartTests.Write(Gallery())), false);
        var slides = doc.PresentationPart!.SlideParts.ToList();
        Assert.Equal(Gallery().Count(), slides.Count);
        foreach (var slide in slides)
        {
            var part = Assert.Single(slide.Parts.Select(p => p.OpenXmlPart).OfType<ExtendedChartPart>());
            Assert.NotNull(part.EmbeddedPackagePart);
            var xml = slide.Slide!.OuterXml;
            Assert.Contains("mc:AlternateContent", xml);
            Assert.Contains("http://schemas.microsoft.com/office/drawing/2014/chartex", xml);
            Assert.Contains("This chart needs PowerPoint 2016 or later.", xml);
            var chartXml = part.ChartSpace!.OuterXml;
            Assert.Contains("cx:externalData", chartXml);
        }
        var waterfall = slides[0].Parts.Select(p => p.OpenXmlPart).OfType<ExtendedChartPart>().Single().ChartSpace!.OuterXml;
        Assert.Contains("layoutId=\"waterfall\"", waterfall);
        Assert.Contains("<cx:subtotals><cx:idx val=\"0\" /><cx:idx val=\"4\" /></cx:subtotals>", waterfall);
        Assert.Contains("Requires=\"cx2\"", slides[1].Slide!.OuterXml);
        var treemap = slides[2].Parts.Select(p => p.OpenXmlPart).OfType<ExtendedChartPart>().Single().ChartSpace!.OuterXml;
        // Two category levels, innermost first; sizes as the values.
        Assert.Contains("<cx:f>Sheet1!$A$2:$B$6</cx:f><cx:lvl ptCount=\"5\"><cx:pt idx=\"0\">North America</cx:pt>", treemap);
        Assert.Contains("numDim type=\"size\"", treemap);
        var pareto = slides[5].Parts.Select(p => p.OpenXmlPart).OfType<ExtendedChartPart>().Single().ChartSpace!.OuterXml;
        Assert.Contains("layoutId=\"paretoLine\"", pareto);
        // PowerPoint's form (a val attribute), not the SDK schema's element text: PowerPoint removes the latter.
        Assert.Contains("<cx:axisId val=\"2\" />", pareto);
        var histogram = slides[4].Parts.Select(p => p.OpenXmlPart).OfType<ExtendedChartPart>().Single().ChartSpace!.OuterXml;
        Assert.Contains("<cx:binCount val=\"5\" />", histogram);
    }

    [Fact]
    public void DefaultLabelsReadLikeTheValueAxis()
    {
        var bridge = Chart(M.ChartType.Waterfall, ["Budget", "Revenue", "COGS", "Actual"], Series("EBITDA", 536500, 865686.24, -182416.75, 1219769.49));
        bridge.ValueAxis = new M.ChartAxis { NumberFormat = "$0.0,,\"M\"" };
        var own = bridge.Clone();
        own.Series[0].Labels = new M.DataLabels { ShowValue = true, NumberFormat = "#,##0" };
        using var doc = PresentationDocument.Open(new MemoryStream(ChartTests.Write([bridge, own])), false);
        string Xml(int i) => doc.PresentationPart!.SlideParts.ElementAt(i).Parts.Select(p => p.OpenXmlPart).OfType<ExtendedChartPart>().Single().ChartSpace!.OuterXml;
        // Office's default value labels, in the axis format rather than the raw 865686.24.
        Assert.Contains("<cx:dataLabels pos=\"outEnd\"><cx:numFmt formatCode=\"$0.0,,&quot;M&quot;\" sourceLinked=\"0\" />", Xml(0));
        // Labels with a format of their own keep it.
        Assert.Contains("<cx:numFmt formatCode=\"#,##0\" sourceLinked=\"0\" />", Xml(1));
        Assert.DoesNotContain("<cx:dataLabels pos=\"outEnd\"><cx:numFmt formatCode=\"$0.0", Xml(1));
    }

    [Fact]
    public void UsesThePictureFallbackWhenGiven()
    {
        var chart = Gallery().First();
        chart.FallbackPng = ByteString.CopyFrom(Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=="));
        using var doc = PresentationDocument.Open(new MemoryStream(ChartTests.Write([chart])), false);
        var slide = doc.PresentationPart!.SlideParts.Single();
        Assert.Single(slide.ImageParts);
        Assert.Contains("<mc:Fallback><p:pic>", slide.Slide!.OuterXml);
    }

    [Fact]
    public void ThePackageSummaryCountsThemAsChartsAndIgnoresTheFallback()
    {
        var charts = Gallery().ToList();
        charts[0].FallbackPng = ByteString.CopyFrom(Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=="));
        var summary = PackageReader.Summarize(ChartTests.Write(charts));
        Assert.Equal(charts.Count, summary.Charts.Count);
        Assert.All(summary.Charts, c => Assert.True(c.HasWorkbook));
        Assert.Empty(summary.Problems);
        Assert.Equal(0, summary.Slides[0].Pictures);
    }

    [Fact]
    public void RejectsTwoSeriesWhereTheTypeHasOne()
    {
        var funnel = Chart(M.ChartType.Funnel, ["A"], Series("x", 1), Series("y", 2));
        Assert.Contains("has one series", Assert.ThrowsAny<Exception>(() => ChartTests.Write([funnel])).ToString());
    }
}
