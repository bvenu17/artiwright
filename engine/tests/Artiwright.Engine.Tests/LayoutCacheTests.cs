using DocumentFormat.OpenXml.Packaging;
using Google.Protobuf;
using Artiwright.Engine.Pptx.Write;
using Artiwright.Engine.Samples;
using Artiwright.Engine.Validation;
using M = Artiwright.Model.V1;

namespace Artiwright.Engine.Tests;

/// <summary>Cached layouts must be indistinguishable from freshly built ones.</summary>
public class LayoutCacheTests
{
    private const long Px = 9525;

    private static M.Element Box(string id, string text) => new()
    {
        CreationId = id,
        Name = id,
        Frame = new M.Rect { X = 10 * Px, Y = 10 * Px, Width = 200 * Px, Height = 50 * Px },
        Placeholder = new M.PlaceholderRef { Type = M.PlaceholderType.Title },
        Shape = new M.Shape { Text = new M.TextBody { Paragraphs = { new M.Paragraph { Runs = { new M.Run { Text = text } } } } } },
    };

    private static byte[] Write()
    {
        var logo = SampleDeck.Asset(TinyPng.Gradient(8, 8, (15, 118, 110), (15, 118, 110)), "image/png", 8, 8);
        var plain = new M.Layout { CreationId = "plain", Name = "Plain", Type = "title", Elements = { Box("t", "Click to edit title") } };
        var branded = new M.Layout
        {
            CreationId = "branded",
            Name = "Branded",
            Type = "obj",
            Elements =
            {
                Box("t2", "Title"),
                new M.Element
                {
                    CreationId = "logo",
                    Name = "logo",
                    Frame = new M.Rect { X = 0, Y = 0, Width = 8 * Px, Height = 8 * Px },
                    Picture = new M.Picture { ImageId = logo.Id },
                },
            },
        };
        var deck = new M.Document
        {
            Presentation = new M.Presentation
            {
                Layouts = { plain, branded },
                Images = { logo },
                Slides = { new M.Slide { CreationId = "s1", LayoutId = "plain" }, new M.Slide { CreationId = "s2", LayoutId = "branded" } },
            },
        };
        return PptxWriter.Write(deck.ToByteArray());
    }

    private static Dictionary<string, (string Xml, int Parts)> Layouts(byte[] file)
    {
        using var doc = PresentationDocument.Open(new MemoryStream(file), false);
        return doc.PresentationPart!.SlideMasterParts.Single().SlideLayoutParts.ToDictionary(
            p => p.SlideLayout!.CommonSlideData!.Name!.Value!,
            p =>
            {
                using var reader = new StreamReader(p.GetStream());
                return (reader.ReadToEnd(), p.Parts.Count());
            });
    }

    [Fact]
    public void ReusedLayoutXmlIsByteIdenticalAndValid()
    {
        LayoutCache.Clear();
        var first = Write(); // builds and caches "Plain"
        var second = Write(); // "Plain" from the cache
        Assert.True(PackageValidator.Validate(second, DocumentKind.Presentation).Valid);
        var a = Layouts(first);
        var b = Layouts(second);
        Assert.Equal(a["Plain"].Xml, b["Plain"].Xml);
        // The picture layout is rebuilt each time (its XML names relationship ids chosen per
        // package) and keeps its image relationship.
        Assert.Equal(2, a["Branded"].Parts);
        Assert.Equal(2, b["Branded"].Parts);
        Assert.Contains("r:embed", b["Branded"].Xml);
    }
}
