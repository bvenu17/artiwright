using DocumentFormat.OpenXml.Packaging;
using Artiwright.Engine.Validation;
using Xunit;
using C = DocumentFormat.OpenXml.Drawing.Charts;
using M = Artiwright.Model.V1;

namespace Artiwright.Engine.Tests;

public class ChartVariantTests
{
    private static M.ChartSeries Series(string name, params double[] values)
    {
        var s = new M.ChartSeries { Name = name };
        s.Values.AddRange(values);
        return s;
    }

    private static M.Chart Chart(M.ChartType type, string title, bool threeD, params M.ChartSeries[] series)
    {
        var chart = new M.Chart { Type = type, ThreeD = threeD, Title = new M.ChartTitle { Text = title } };
        chart.Categories.AddRange(["Q1", "Q2", "Q3", "Q4"]);
        chart.Series.AddRange(series);
        return chart;
    }

    /// <summary>3D column, bar, line, area and pie; pie-of-pie and bar-of-pie; surface and contour.</summary>
    public static IEnumerable<M.Chart> Gallery()
    {
        M.ChartSeries[] two = [Series("North", 12, 15, 11, 18), Series("South", 8, 9, 13, 10)];
        yield return Chart(M.ChartType.Column, "3D column", true, two.Select(s => s.Clone()).ToArray());
        yield return Chart(M.ChartType.Bar, "3D bar", true, two.Select(s => s.Clone()).ToArray());
        yield return Chart(M.ChartType.Line, "3D line", true, two.Select(s => s.Clone()).ToArray());
        yield return Chart(M.ChartType.Area, "3D area", true, two.Select(s => s.Clone()).ToArray());
        yield return Chart(M.ChartType.Pie, "3D pie", true, Series("Mix", 45, 25, 20, 10));
        var ofPie = new M.Chart { Type = M.ChartType.PieOfPie, Title = new M.ChartTitle { Text = "Pie of pie" } };
        ofPie.Categories.AddRange(["Enterprise", "Mid-market", "SMB", "Startups", "Education", "Other"]);
        ofPie.Series.Add(Series("ARR", 48, 30, 9, 6, 4, 3));
        ofPie.Split = new M.PieSplit { By = "position", Value = 3 };
        yield return ofPie;
        var barOfPie = ofPie.Clone();
        barOfPie.Type = M.ChartType.BarOfPie;
        barOfPie.Title.Text = "Bar of pie";
        barOfPie.Split = new M.PieSplit { By = "percent", Value = 10 };
        yield return barOfPie;
        M.ChartSeries[] grid = [Series("Low", 1, 2, 3, 2), Series("Mid", 2, 4, 5, 3), Series("High", 3, 5, 7, 4)];
        yield return Chart(M.ChartType.Surface, "Surface", false, grid.Select(s => s.Clone()).ToArray());
        yield return Chart(M.ChartType.Contour, "Contour", false, grid.Select(s => s.Clone()).ToArray());
    }

    [Fact]
    public void EveryVariantValidates()
    {
        var bytes = ChartTests.Write(Gallery());
        if (Environment.GetEnvironmentVariable("ARTIWRIGHT_OUT") is { Length: > 0 } dir)
        {
            File.WriteAllBytes(Path.Combine(dir, "chart-variants.pptx"), bytes);
        }
        var report = PackageValidator.Validate(bytes, DocumentKind.Presentation);
        Assert.True(report.Valid, string.Join("\n", report.Issues.Select(i => $"{i.Code} {i.Part} {i.Path}: {i.Message}")));
    }

    [Fact]
    public void WritesThe3DElementsAndAxes()
    {
        using var doc = PresentationDocument.Open(new MemoryStream(ChartTests.Write(Gallery())), false);
        var charts = doc.PresentationPart!.SlideParts.Select(s => s.ChartParts.Single().ChartSpace!).ToList();
        Assert.NotNull(charts[0].Descendants<C.Bar3DChart>().SingleOrDefault());
        Assert.NotNull(charts[0].Descendants<C.View3D>().SingleOrDefault());
        // 3D lines, 3D areas and surfaces have a depth (series) axis.
        Assert.Single(charts[2].Descendants<C.SeriesAxis>());
        Assert.Equal(3, charts[2].Descendants<C.Line3DChart>().Single().Elements<C.AxisId>().Count());
        Assert.NotNull(charts[4].Descendants<C.Pie3DChart>().SingleOrDefault());
        var ofPie = charts[5].Descendants<C.OfPieChart>().Single();
        Assert.Equal(C.SplitValues.Position, ofPie.GetFirstChild<C.SplitType>()!.Val!.Value);
        Assert.Equal(90, charts[8].Descendants<C.RotateX>().Single().Val!.Value);
    }

    [Fact]
    public void RejectsThreeDWhereItDoesNotApply()
    {
        var scatter = Chart(M.ChartType.Radar, "x", true, Series("a", 1, 2, 3, 4));
        Assert.Contains("3D is for column, bar, line, area and pie", Assert.ThrowsAny<Exception>(() => ChartTests.Write([scatter])).ToString());
    }
}
