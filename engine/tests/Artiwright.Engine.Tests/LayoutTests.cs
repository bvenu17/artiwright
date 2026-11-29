using DocumentFormat.OpenXml.Packaging;
using Google.Protobuf;
using Artiwright.Engine.Pptx.Write;
using Artiwright.Engine.Samples;
using Artiwright.Engine.Validation;
using A = DocumentFormat.OpenXml.Drawing;
using M = Artiwright.Model.V1;
using P = DocumentFormat.OpenXml.Presentation;

namespace Artiwright.Engine.Tests;

public class LayoutTests
{
    private const long Px = 9525;

    private static M.Rect Frame(int x, int y, int w, int h) => new() { X = x * Px, Y = y * Px, Width = w * Px, Height = h * Px };

    private static M.Element Placeholder(string name, M.PlaceholderType type, uint index, M.Rect? frame, string prompt = "")
    {
        var element = new M.Element
        {
            CreationId = name,
            Name = name,
            Placeholder = new M.PlaceholderRef { Type = type, Index = index },
            Shape = new M.Shape
            {
                Text = new M.TextBody { Paragraphs = { new M.Paragraph { Runs = { new M.Run { Text = prompt } } } } },
            },
        };
        if (frame is not null) element.Frame = frame;
        return element;
    }

    private static M.Document Deck()
    {
        var logo = SampleDeck.Asset(TinyPng.Gradient(32, 32, (15, 118, 110), (15, 118, 110)), "image/png", 32, 32);
        var master = new M.Master
        {
            CreationId = "master",
            Background = new M.Background { Fill = new M.Fill { Solid = new M.SolidFill { Color = new M.Color { Rgb = "F8FAFC" } } } },
            TextStyles = new M.MasterTextStyles
            {
                Title = new M.LevelStyle { Run = new M.RunProps { Size = 4000, Bold = true, Color = new M.Color { Theme = M.ThemeColor.Tx1 } } },
                Body =
                {
                    new M.LevelStyle
                    {
                        Run = new M.RunProps { Size = 2400 },
                        Paragraph = new M.ParagraphProps { MarginLeft = 24 * Px, Indent = -18 * Px, Bullet = new M.Bullet { Char = new M.CharBullet { Char = "•" } } },
                    },
                    new M.LevelStyle { Run = new M.RunProps { Size = 2000 }, Paragraph = new M.ParagraphProps { MarginLeft = 48 * Px, Indent = -18 * Px } },
                },
                Other = new M.LevelStyle { Run = new M.RunProps { Size = 1800 } },
            },
            Elements =
            {
                Placeholder("master-title", M.PlaceholderType.Title, 0, Frame(88, 38, 1104, 139), "Click to edit title"),
                Placeholder("master-body", M.PlaceholderType.Body, 1, Frame(88, 192, 1104, 457), "Click to edit text"),
                Placeholder("master-number", M.PlaceholderType.SlideNumber, 12, Frame(904, 667, 288, 38)),
                new M.Element { CreationId = "logo", Name = "logo", Frame = Frame(1216, 16, 48, 48), Picture = new M.Picture { ImageId = logo.Id }, Description = "Logo" },
            },
        };
        var titleLayout = new M.Layout
        {
            CreationId = "layout-title",
            Name = "Title Slide",
            Type = "title",
            Elements =
            {
                Placeholder("title", M.PlaceholderType.CenterTitle, 0, Frame(160, 118, 960, 251), "Click to add title"),
                Placeholder("subtitle", M.PlaceholderType.Subtitle, 1, Frame(160, 360, 960, 166), "Click to add subtitle"),
            },
        };
        // Subtitle: no bullet, no indent, centered (overrides the master body style).
        var subtitle = titleLayout.Elements[1].Shape.Text;
        subtitle.ListStyle.Add(new M.LevelStyle
        {
            Align = M.ParagraphAlign.Center,
            Paragraph = new M.ParagraphProps { MarginLeft = 0, Indent = 0, Bullet = new M.Bullet { None = new M.NoBullet() } },
            Run = new M.RunProps { Size = 2400 },
        });
        var contentLayout = new M.Layout
        {
            CreationId = "layout-content",
            Name = "Title and Content",
            Type = "obj",
            Background = new M.Background { Fill = new M.Fill { Solid = new M.SolidFill { Color = new M.Color { Rgb = "FFFFFF" } } } },
            Elements =
            {
                Placeholder("title", M.PlaceholderType.Title, 0, Frame(88, 38, 1104, 139), "Click to add title"),
                Placeholder("body", M.PlaceholderType.Object, 1, Frame(88, 192, 1104, 457), "Click to add text"),
                Placeholder("number", M.PlaceholderType.SlideNumber, 12, Frame(904, 667, 288, 38)),
            },
        };

        contentLayout.Elements[1].Shape.Text.Body = new M.BodyProps { Vertical = "eaVert" };
        var cover = new M.Slide { CreationId = "s1", LayoutId = "layout-title" };
        cover.Elements.Add(Placeholder("title", M.PlaceholderType.CenterTitle, 0, null, "Quarterly review"));
        cover.Elements.Add(Placeholder("subtitle", M.PlaceholderType.Subtitle, 1, null, "October 2026"));

        var content = new M.Slide
        {
            CreationId = "s2",
            LayoutId = "layout-content",
            Background = new M.Background { Fill = new M.Fill { Solid = new M.SolidFill { Color = new M.Color { Rgb = "FFF7ED" } } } },
        };
        content.Elements.Add(Placeholder("title", M.PlaceholderType.Title, 0, null, "Highlights"));
        var body = Placeholder("body", M.PlaceholderType.Object, 1, null);
        body.Shape.Text.Paragraphs.Clear();
        body.Shape.Text.Paragraphs.Add(new M.Paragraph { Runs = { new M.Run { Text = "Revenue up 18%" } } });
        body.Shape.Text.Paragraphs.Add(new M.Paragraph { Props = new M.ParagraphProps { Level = 1 }, Runs = { new M.Run { Text = "Enterprise led" } } });
        content.Elements.Add(body);
        var number = Placeholder("number", M.PlaceholderType.SlideNumber, 12, null);
        number.Shape.Text.Paragraphs[0].Runs[0] = new M.Run { Field = "slidenum", Text = "2" };
        content.Elements.Add(number);

        var presentation = new M.Presentation { Master = master, Layouts = { titleLayout, contentLayout }, Slides = { cover, content }, Images = { logo } };
        return new M.Document { Presentation = presentation };
    }

    private static PresentationDocument Open() => PresentationDocument.Open(new MemoryStream(PptxWriter.Write(Deck().ToByteArray())), false);

    [Fact]
    public void LayoutDeckPassesOpenXmlValidator()
    {
        var report = PackageValidator.Validate(PptxWriter.Write(Deck().ToByteArray()), DocumentKind.Presentation);
        Assert.True(report.Valid, string.Join("\n", report.Issues.Select(i => $"{i.Code} {i.Part} {i.Path}: {i.Message}")));
    }

    [Fact]
    public void WritesMasterWithLayoutsInOrder()
    {
        using var doc = Open();
        var master = doc.PresentationPart!.SlideMasterParts.Single();
        var ids = master.SlideMaster!.SlideLayoutIdList!.Elements<P.SlideLayoutId>().ToList();
        Assert.Equal([2147483649u, 2147483650u], ids.Select(i => i.Id!.Value));
        var layouts = ids.Select(i => ((SlideLayoutPart)master.GetPartById(i.RelationshipId!)).SlideLayout!).ToList();
        Assert.Equal(["Title Slide", "Title and Content"], layouts.Select(l => l.CommonSlideData!.Name!.Value));
        Assert.Equal(P.SlideLayoutValues.Title, layouts[0].Type!.Value);
        Assert.NotNull(master.SlideMaster.CommonSlideData!.Background!.BackgroundProperties);
        Assert.Single(master.ImageParts);
    }

    [Fact]
    public void WritesMasterTextStyles()
    {
        using var doc = Open();
        var styles = doc.PresentationPart!.SlideMasterParts.Single().SlideMaster!.TextStyles!;
        Assert.Equal(4000, styles.TitleStyle!.Level1ParagraphProperties!.GetFirstChild<A.DefaultRunProperties>()!.FontSize!.Value);
        var body1 = styles.BodyStyle!.Level1ParagraphProperties!;
        Assert.Equal(-18 * 9525, body1.Indent!.Value);
        Assert.NotNull(body1.GetFirstChild<A.CharacterBullet>());
        Assert.Equal(2000, styles.BodyStyle.Level2ParagraphProperties!.GetFirstChild<A.DefaultRunProperties>()!.FontSize!.Value);
    }

    [Fact]
    public void SlidesUseTheirLayoutAndInheritPlaceholderPositions()
    {
        using var doc = Open();
        var slides = doc.PresentationPart!.SlideParts.ToList();
        var byTitle = slides.ToDictionary(s => s.Slide!.InnerText.Contains("Quarterly") ? "cover" : "content");
        Assert.Equal("Title Slide", byTitle["cover"].SlideLayoutPart!.SlideLayout!.CommonSlideData!.Name!.Value);
        Assert.Equal("Title and Content", byTitle["content"].SlideLayoutPart!.SlideLayout!.CommonSlideData!.Name!.Value);

        var title = byTitle["cover"].Slide!.Descendants<P.Shape>().First();
        Assert.Equal(P.PlaceholderValues.CenteredTitle, title.NonVisualShapeProperties!.ApplicationNonVisualDrawingProperties!.PlaceholderShape!.Type!.Value);
        Assert.Null(title.ShapeProperties!.Transform2D);   // inherits the layout position
        Assert.Null(title.ShapeProperties.GetFirstChild<A.PresetGeometry>());

        var body = byTitle["content"].Slide!.Descendants<P.Shape>().ElementAt(1);
        var ph = body.NonVisualShapeProperties!.ApplicationNonVisualDrawingProperties!.PlaceholderShape!;
        Assert.Null(ph.Type);                               // "obj" is the default and is omitted
        Assert.Equal(1u, ph.Index!.Value);
    }

    [Fact]
    public void WritesSlideNumberFieldsAndSlideBackgrounds()
    {
        using var doc = Open();
        var content = doc.PresentationPart!.SlideParts.Single(s => s.Slide!.InnerText.Contains("Highlights"));
        var field = Assert.Single(content.Slide!.Descendants<A.Field>());
        Assert.Equal("slidenum", field.Type!.Value);
        Assert.NotNull(content.Slide.CommonSlideData!.Background);
    }

    [Fact]
    public void RejectsUnknownLayoutReferences()
    {
        var deck = Deck();
        deck.Presentation.Slides[0].LayoutId = "nope";
        var error = Assert.Throws<ArgumentException>(() => PptxWriter.Write(deck.ToByteArray()));
        Assert.Contains("layout", error.Message);
    }

    [Fact]
    public void WritesPlaceholderListStylesAndVerticalText()
    {
        using var doc = Open();
        var layouts = doc.PresentationPart!.SlideMasterParts.Single().SlideLayoutParts.Select(p => p.SlideLayout!).ToList();
        var title = layouts.Single(l => l.CommonSlideData!.Name == "Title Slide");
        var subtitle = title.Descendants<P.Shape>().ElementAt(1);
        var level1 = subtitle.TextBody!.ListStyle!.Level1ParagraphProperties!;
        Assert.NotNull(level1.GetFirstChild<A.NoBullet>());
        Assert.Equal(A.TextAlignmentTypeValues.Center, level1.Alignment!.Value);
        Assert.Equal(0, level1.LeftMargin!.Value);

        var content = layouts.Single(l => l.CommonSlideData!.Name == "Title and Content");
        var body = content.Descendants<P.Shape>().ElementAt(1);
        Assert.Equal(A.TextVerticalValues.EastAsianVetical, body.TextBody!.BodyProperties!.Vertical!.Value);
    }
}
