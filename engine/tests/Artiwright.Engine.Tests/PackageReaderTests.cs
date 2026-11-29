using DocumentFormat.OpenXml.Packaging;
using Artiwright.Engine.Validation;
using C = DocumentFormat.OpenXml.Drawing.Charts;

namespace Artiwright.Engine.Tests;

/// <summary>The finalizer's re-import: structure, creation ids and chart data read back from a .pptx.</summary>
public class PackageReaderTests
{
    [Fact]
    public void SummarizesSlidesAndChecksEveryChart()
    {
        var charts = ChartTests.Gallery().ToList();
        var summary = PackageReader.Summarize(ChartTests.Write(charts));
        Assert.True(summary.Readable);
        Assert.Equal(charts.Count, summary.SlideCount);
        Assert.Empty(summary.Problems);
        Assert.Equal(charts.Count, summary.Charts.Count);
        Assert.All(summary.Charts, c =>
        {
            Assert.True(c.HasWorkbook);
            Assert.True(c.CheckedRefs > 0);
            Assert.Empty(c.Mismatches);
        });
        Assert.All(summary.Slides, s => Assert.Equal(1, s.Charts));
    }

    [Fact]
    public void ReportsACacheThatDisagreesWithTheWorkbook()
    {
        var bytes = ChartTests.Write(ChartTests.Gallery().Take(1));
        using var stream = new MemoryStream();
        stream.Write(bytes);
        using (var doc = PresentationDocument.Open(stream, true))
        {
            var chart = doc.PresentationPart!.SlideParts.Single().ChartParts.Single();
            var point = chart.ChartSpace!.Descendants<C.NumericPoint>().First();
            point.NumericValue!.Text = "999";
            chart.ChartSpace.Save();
        }
        var summary = PackageReader.Summarize(stream.ToArray());
        var problem = Assert.Single(summary.Problems);
        Assert.Equal("chart/cache-mismatch", problem.Code);
        Assert.Contains("cache 999", Assert.Single(summary.Charts).Mismatches.Single());
    }

    [Fact]
    public void ReportsAnUnreadableFile()
    {
        var summary = PackageReader.Summarize([1, 2, 3, 4]);
        Assert.False(summary.Readable);
        Assert.Equal("package/unreadable", Assert.Single(summary.Problems).Code);
    }

    [Fact]
    public void ListsLinksOutOfThePackageButNotWebLinks()
    {
        var bytes = ChartTests.Write(ChartTests.Gallery().Take(1));
        using var stream = new MemoryStream();
        stream.Write(bytes);
        using (var doc = PresentationDocument.Open(stream, true))
        {
            var slide = doc.PresentationPart!.SlideParts.Single();
            slide.AddExternalRelationship(
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image",
                new Uri("file://fileserver/share/logo.png"));
            slide.AddHyperlinkRelationship(new Uri("file:///C:/Users/someone/notes.docx"), true);
            slide.AddHyperlinkRelationship(new Uri("https://example.com/report"), true);
            slide.AddHyperlinkRelationship(new Uri("mailto:team@example.com"), true);
        }
        var summary = PackageReader.Summarize(stream.ToArray());
        Assert.Empty(summary.Problems);
        Assert.Equal(2, summary.ExternalLinks.Count);
        var resource = Assert.Single(summary.ExternalLinks, l => l.Kind == "resource");
        Assert.Equal("image", resource.Type);
        Assert.Contains("fileserver/share/logo.png", resource.Target);
        var link = Assert.Single(summary.ExternalLinks, l => l.Kind == "hyperlink");
        Assert.Contains("notes.docx", link.Target);
    }

    [Fact]
    public void ListsNoLinksForAFileWithout()
    {
        Assert.Empty(PackageReader.Summarize(ChartTests.Write(ChartTests.Gallery().Take(1))).ExternalLinks);
    }
}
