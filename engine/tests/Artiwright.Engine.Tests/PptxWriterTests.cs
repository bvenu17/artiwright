using DocumentFormat.OpenXml.Packaging;
using Google.Protobuf;
using Artiwright.Engine.Pptx.Write;
using Artiwright.Engine.Samples;
using Artiwright.Engine.Validation;
using A = DocumentFormat.OpenXml.Drawing;
using M = Artiwright.Model.V1;
using P = DocumentFormat.OpenXml.Presentation;

namespace Artiwright.Engine.Tests;

public class PptxWriterTests
{
    private static byte[] SampleBytes() => PptxWriter.Write(SampleDeck.Build().ToByteArray());

    [Fact]
    public void SampleDeckPassesOpenXmlValidator()
    {
        var report = PackageValidator.Validate(SampleBytes(), DocumentKind.Presentation);
        Assert.True(report.Valid, string.Join("\n", report.Issues.Select(i => $"{i.Code} {i.Part} {i.Path}: {i.Message}")));
    }

    [Fact]
    public void WritesSlidesInOrderWithUniqueShapeIds()
    {
        using var doc = PresentationDocument.Open(new MemoryStream(SampleBytes()), false);
        var presentation = doc.PresentationPart!;
        var slideIds = presentation.Presentation!.SlideIdList!.Elements<P.SlideId>().ToList();
        Assert.Equal(5, slideIds.Count);
        Assert.Equal(256u, slideIds[0].Id!.Value);

        var second = (SlidePart)presentation.GetPartById(slideIds[1].RelationshipId!);
        var ids = second.Slide!.Descendants<P.NonVisualDrawingProperties>().Select(p => p.Id!.Value).ToList();
        Assert.Equal(ids.Count, ids.Distinct().Count());
        Assert.Contains("Gradient + shadow", second.Slide.InnerText);
    }

    [Fact]
    public void UsesSixteenByNineByDefault()
    {
        var bytes = PptxWriter.Write(new M.Document { Presentation = new M.Presentation() }.ToByteArray());
        using var doc = PresentationDocument.Open(new MemoryStream(bytes), false);
        var size = doc.PresentationPart!.Presentation!.SlideSize!;
        Assert.Equal(12_192_000, size.Cx!.Value);
        Assert.Equal(6_858_000, size.Cy!.Value);
    }

    [Fact]
    public void ThemeHasMinimumFormatStyles()
    {
        using var doc = PresentationDocument.Open(new MemoryStream(SampleBytes()), false);
        var theme = doc.PresentationPart!.ThemePart!.Theme!;
        var format = theme.ThemeElements!.FormatScheme!;
        Assert.True(format.FillStyleList!.ChildElements.Count >= 3);
        Assert.True(format.LineStyleList!.ChildElements.Count >= 3);
        Assert.True(format.EffectStyleList!.ChildElements.Count >= 3);
        Assert.True(format.BackgroundFillStyleList!.ChildElements.Count >= 3);
    }

    [Fact]
    public void RejectsInvalidColors()
    {
        var doc = SampleDeck.Build();
        doc.Presentation.Slides[0].Elements[0].Shape.Fill.Solid.Color = new M.Color { Rgb = "blue" };
        Assert.Throws<ArgumentException>(() => PptxWriter.Write(doc.ToByteArray()));
    }

    [Fact]
    public void WritesThemeAndRgbColors()
    {
        using var doc = PresentationDocument.Open(new MemoryStream(SampleBytes()), false);
        var slide = doc.PresentationPart!.SlideParts.Select(s => s.Slide!).First(s => s.InnerText.Contains("Gradient + shadow"));
        Assert.Contains(slide.Descendants<A.SchemeColor>(), c => c.Val! == A.SchemeColorValues.Accent1);
        Assert.Contains(slide.Descendants<A.RgbColorModelHex>(), c => c.Val == "FACC15");
    }

    [Fact]
    public void WritesModelThemeWithDefaultsForEmptySlots()
    {
        using var doc = PresentationDocument.Open(new MemoryStream(SampleBytes()), false);
        var scheme = doc.PresentationPart!.ThemePart!.Theme!.ThemeElements!.ColorScheme!;
        Assert.Equal("0F766E", scheme.Accent1Color!.RgbColorModelHex!.Val!.Value);
        Assert.Equal("7A3FC2", scheme.Accent4Color!.RgbColorModelHex!.Val!.Value);
        var fonts = doc.PresentationPart.ThemePart.Theme.ThemeElements.FontScheme!;
        Assert.Equal("Georgia", fonts.MajorFont!.LatinFont!.Typeface!.Value);
    }

    [Fact]
    public void WritesGeometryFillsLinesAndEffects()
    {
        using var doc = PresentationDocument.Open(new MemoryStream(SampleBytes()), false);
        var slide = doc.PresentationPart!.SlideParts.Select(s => s.Slide!).First(s => s.InnerText.Contains("Gradient + shadow"));
        Assert.Contains(slide.Descendants<A.PresetGeometry>(), g => g.Preset! == A.ShapeTypeValues.RightArrow);
        Assert.Single(slide.Descendants<A.CustomGeometry>());
        Assert.Single(slide.Descendants<A.GradientFill>());
        Assert.Single(slide.Descendants<A.PatternFill>());
        Assert.Single(slide.Descendants<A.OuterShadow>());
        Assert.Contains(slide.Descendants<A.PresetDash>(), d => d.Val! == A.PresetLineDashValues.Dash);
        Assert.Contains(slide.Descendants<A.Transform2D>(), x => x.Rotation?.Value == 900_000);
        Assert.Contains(slide.Descendants<A.ShapeGuide>(), g => g.Formula == "val 8000");
    }

    [Fact]
    public void WritesBulletsSpacingAndHyperlinks()
    {
        using var doc = PresentationDocument.Open(new MemoryStream(SampleBytes()), false);
        var part = doc.PresentationPart!.SlideParts.First(s => s.Slide!.InnerText.Contains("Rich text"));
        var slide = part.Slide!;
        Assert.Equal(2, slide.Descendants<A.CharacterBullet>().Count());
        // Hanging indent: negative indent keeps a gap between bullet and text.
        var bulleted = slide.Descendants<A.ParagraphProperties>().First(p => p.GetFirstChild<A.CharacterBullet>() is not null);
        Assert.Equal(-18 * 9525, bulleted.Indent!.Value);
        Assert.Equal(24 * 9525, bulleted.LeftMargin!.Value);
        Assert.Equal(2, slide.Descendants<A.AutoNumberedBullet>().Count());
        Assert.Contains(slide.Descendants<A.RunProperties>(), r => r.Baseline?.Value == 30_000);
        Assert.Single(slide.Descendants<A.Break>());
        var link = Assert.Single(slide.Descendants<A.HyperlinkOnClick>());
        var rel = Assert.Single(part.HyperlinkRelationships);
        Assert.Equal(rel.Id, link.Id!.Value);
        Assert.Equal("https://github.com/bvenu17/artiwright", rel.Uri.ToString());
    }

    [Theory]
    [InlineData("notAShape")]
    [InlineData("RoundRect")]
    public void RejectsUnknownPresets(string preset)
    {
        var doc = SampleDeck.Build();
        doc.Presentation.Slides[0].Elements[0].Shape.Preset = preset;
        var error = Assert.Throws<ArgumentException>(() => PptxWriter.Write(doc.ToByteArray()));
        Assert.Contains("preset geometry", error.Message);
    }

    [Fact]
    public void RejectsNonHttpLinks()
    {
        var doc = SampleDeck.Build();
        var run = doc.Presentation.Slides[2].Elements[2].Shape.Text.Paragraphs[0].Runs[1];
        run.Props.Link.Url = "javascript:alert(1)";
        Assert.Throws<ArgumentException>(() => PptxWriter.Write(doc.ToByteArray()));
    }

    [Fact]
    public void WritesPicturesWithCropClipAndSvgFallback()
    {
        using var doc = PresentationDocument.Open(new MemoryStream(SampleBytes()), false);
        var part = doc.PresentationPart!.SlideParts.First(s => s.Slide!.InnerText.Contains("Pictures"));
        var pics = part.Slide!.Descendants<P.Picture>().ToList();
        Assert.Equal(3, pics.Count);
        Assert.All(pics, p => Assert.False(string.IsNullOrEmpty(p.NonVisualPictureProperties!.NonVisualDrawingProperties!.Description)));
        Assert.Single(part.Slide.Descendants<A.SourceRectangle>());
        Assert.Contains(part.Slide.Descendants<A.PresetGeometry>(), g => g.Preset! == A.ShapeTypeValues.Ellipse);
        var svg = Assert.Single(part.Slide.Descendants<DocumentFormat.OpenXml.Office2019.Drawing.SVG.SVGBlip>());
        Assert.Equal("image/svg+xml", part.GetPartById(svg.Embed!.Value!).ContentType);
    }

    [Fact]
    public void SharesImagePartsAcrossSlides()
    {
        using var doc = PresentationDocument.Open(new MemoryStream(SampleBytes()), false);
        var images = doc.PresentationPart!.SlideParts.SelectMany(s => s.ImageParts).Distinct().ToList();
        Assert.Equal(3, images.Count); // photo, fallback, svg: the photo used on two slides is stored once
        Assert.Equal(2, doc.PresentationPart.SlideParts.Count(s => s.ImageParts.Any(i => i.Uri == images[0].Uri)));
    }

    [Fact]
    public void RejectsPicturesWithMissingImages()
    {
        var doc = SampleDeck.Build();
        doc.Presentation.Slides[3].Elements[1].Picture.ImageId = "missing";
        var error = Assert.Throws<ArgumentException>(() => PptxWriter.Write(doc.ToByteArray()));
        Assert.Contains("not in the presentation", error.Message);
    }

    [Fact]
    public void WritesNativeTablesWithMergesBordersAndFills()
    {
        using var doc = PresentationDocument.Open(new MemoryStream(SampleBytes()), false);
        var slide = doc.PresentationPart!.SlideParts.Select(s => s.Slide!).First(s => s.InnerText.Contains("Tables"));
        var table = Assert.Single(slide.Descendants<A.Table>());
        Assert.Equal(4, table.TableGrid!.Elements<A.GridColumn>().Count());
        var rows = table.Elements<A.TableRow>().ToList();
        Assert.Equal(4, rows.Count);
        Assert.All(rows, r => Assert.Equal(4, r.Elements<A.TableCell>().Count()));
        var headerCells = rows[0].Elements<A.TableCell>().ToList();
        Assert.Equal(2, headerCells[1].GridSpan!.Value);
        Assert.True(headerCells[2].HorizontalMerge!.Value);
        Assert.Equal(2, rows[2].Elements<A.TableCell>().Last().RowSpan!.Value);
        Assert.True(rows[3].Elements<A.TableCell>().Last().VerticalMerge!.Value);
        Assert.NotNull(headerCells[0].TableCellProperties!.GetFirstChild<A.SolidFill>());
        Assert.NotNull(headerCells[0].TableCellProperties!.GetFirstChild<A.LeftBorderLineProperties>());
        Assert.Equal("ARR by segment", slide.Descendants<P.NonVisualDrawingProperties>().Single(p => p.Name == "arr-table").Description!.Value);
    }

    [Fact]
    public void RejectsRaggedTables()
    {
        var doc = SampleDeck.Build();
        var table = doc.Presentation.Slides[4].Elements[1].Table;
        table.Rows[1].Cells.RemoveAt(0);
        var error = Assert.Throws<ArgumentException>(() => PptxWriter.Write(doc.ToByteArray()));
        Assert.Contains("columns", error.Message);
    }

    [Fact]
    public void WritesExplicitNoFillAndNoLine()
    {
        // Regression: the oneof field "none" is KindOneofCase.None_ in C#; None means "unset".
        var doc = SampleDeck.Build();
        var shape = doc.Presentation.Slides[1].Elements[1].Shape;
        shape.Fill = new M.Fill { None = new M.NoFill() };
        shape.Line = new M.Line { Fill = new M.Fill { None = new M.NoFill() } };
        using var package = PresentationDocument.Open(new MemoryStream(PptxWriter.Write(doc.ToByteArray())), false);
        var slide = package.PresentationPart!.SlideParts.Select(s => s.Slide!).First(s => s.InnerText.Contains("Gradient + shadow"));
        var spPr = slide.Descendants<P.Shape>().First(s => s.NonVisualShapeProperties!.NonVisualDrawingProperties!.Name == "card").ShapeProperties!;
        Assert.NotNull(spPr.GetFirstChild<A.NoFill>());
        Assert.NotNull(spPr.GetFirstChild<A.Outline>()!.GetFirstChild<A.NoFill>());
    }
}
