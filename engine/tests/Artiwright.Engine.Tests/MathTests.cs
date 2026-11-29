using DocumentFormat.OpenXml.Packaging;
using Google.Protobuf;
using Artiwright.Engine.Pptx.Write;
using Artiwright.Engine.Validation;
using Xunit;
using M = Artiwright.Model.V1;

namespace Artiwright.Engine.Tests;

public class MathTests
{
    private const long Px = 9525;

    private static byte[] Deck(string omml)
    {
        var paragraph = new M.Paragraph { Math = omml, Align = M.ParagraphAlign.Center, EndProps = new M.RunProps { Size = 2100 } };
        paragraph.Runs.Add(new M.Run { Text = "(a + b)/2" });
        var shape = new M.Shape { Preset = "rect", TextBox = true, Text = new M.TextBody() };
        shape.Text.Paragraphs.Add(paragraph);
        var slide = new M.Slide { CreationId = "s0" };
        slide.Elements.Add(new M.Element { CreationId = "e0", Name = "equation", Frame = new M.Rect { X = 80 * Px, Y = 80 * Px, Width = 600 * Px, Height = 120 * Px }, Shape = shape });
        var presentation = new M.Presentation();
        presentation.Slides.Add(slide);
        return PptxWriter.Write(new M.Document { Presentation = presentation }.ToByteArray());
    }

    [Fact]
    public void WritesAnEquationWithAPlainTextFallback()
    {
        var bytes = Deck("<m:f><m:num><m:r><m:t>a+b</m:t></m:r></m:num><m:den><m:r><m:t>2</m:t></m:r></m:den></m:f>");
        Assert.True(PackageValidator.Validate(bytes, DocumentKind.Presentation).Valid);
        using var doc = PresentationDocument.Open(new MemoryStream(bytes), false);
        var xml = doc.PresentationPart!.SlideParts.Single().Slide!.OuterXml;
        Assert.Contains("Requires=\"a14\"", xml);
        Assert.Contains("<a14:m", xml);
        Assert.Contains("<m:jc m:val=\"centerGroup\" />", xml);
        Assert.Contains("<m:oMath><m:f>", xml);
        // Each math run carries the text properties, where PowerPoint reads size and color.
        Assert.Contains("<m:r><a:rPr lang=\"en-US\" sz=\"2100\"", xml);
        Assert.Contains("<a:t>(a + b)/2</a:t>", xml);
        Assert.Empty(PackageReader.Summarize(bytes).Problems);
    }

    [Fact]
    public void RejectsMalformedOmml()
    {
        Assert.Contains("not well-formed", Assert.ThrowsAny<Exception>(() => Deck("<m:f><m:num>")).ToString());
    }
}
