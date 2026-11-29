using DocumentFormat.OpenXml.Packaging;
using Google.Protobuf;
using Artiwright.Engine.Pptx.Write;
using Artiwright.Engine.Validation;
using CM = DocumentFormat.OpenXml.Office2021.PowerPoint.Comment;
using M = Artiwright.Model.V1;
using P = DocumentFormat.OpenXml.Presentation;

namespace Artiwright.Engine.Tests;

/// <summary>Modern threaded comments: authors part, per-slide comment parts and the slide extension.</summary>
public class CommentTests
{
    private const long Px = 9525;
    private const string Ada = "0b7a9e2c-1111-4222-8333-944455556666";
    private const string Lin = "1c8b0f3d-2222-4333-8444-a55566667777";
    private const string Box = "2d9c1a4e-3333-4444-8555-b66677778888";

    private static byte[] Write(bool unknownAuthor = false)
    {
        var slide = new M.Slide { CreationId = "3e0d2b5f-4444-4555-8666-c77788889999" };
        slide.Elements.Add(new M.Element
        {
            CreationId = Box,
            Name = "revenue",
            Frame = new M.Rect { X = 80 * Px, Y = 80 * Px, Width = 300 * Px, Height = 100 * Px },
            Shape = new M.Shape { Preset = "rect" },
        });
        slide.Comments.Add(new M.Comment
        {
            Id = "4f1e3c6a-5555-4666-8777-d8889999aaaa",
            AuthorId = Ada,
            Text = "Is this the audited number?",
            Created = "2026-09-29T10:00:00Z",
            TargetId = Box,
            Replies =
            {
                new M.CommentReply { Id = "5a2f4d7b-6666-4777-8888-e999aaaabbbb", AuthorId = unknownAuthor ? "6b3a5e8c-7777-4888-8999-faaabbbbcccc" : Lin, Text = "Yes, from the Q3 close.", Created = "2026-09-29T10:05:00Z" },
            },
        });
        slide.Comments.Add(new M.Comment
        {
            Id = "7c4b6f9d-8888-4999-8aaa-0bbbccccdddd",
            AuthorId = Lin,
            Text = "Add a source line.\nSmall, bottom left.",
            Created = "2026-09-29T11:00:00Z",
            X = 600 * Px,
            Y = 400 * Px,
            Resolved = true,
        });
        var presentation = new M.Presentation { Slides = { slide } };
        presentation.Authors.Add(new M.CommentAuthor { Id = Ada, Name = "Ada Byron" });
        presentation.Authors.Add(new M.CommentAuthor { Id = Lin, Name = "Lin Wei", Initials = "LW", UserId = "lin@example.com" });
        return PptxWriter.Write(new M.Document { Presentation = presentation }.ToByteArray());
    }

    [Fact]
    public void WritesValidThreadedComments()
    {
        var bytes = Write();
        if (Environment.GetEnvironmentVariable("ARTIWRIGHT_OUT") is { Length: > 0 } dir)
        {
            File.WriteAllBytes(Path.Combine(dir, "comments.pptx"), bytes);
        }
        var report = PackageValidator.Validate(bytes, DocumentKind.Presentation);
        Assert.True(report.Valid, string.Join("\n", report.Issues.Select(i => $"{i.Code} {i.Part} {i.Path}: {i.Message}")));
        Assert.Empty(PackageReader.Summarize(bytes).Problems);
    }

    [Fact]
    public void AttachesCommentsToTheirSlideAndObject()
    {
        using var doc = PresentationDocument.Open(new MemoryStream(Write()), false);
        var authors = doc.PresentationPart!.GetPartsOfType<PowerPointAuthorsPart>().Single().AuthorList!;
        Assert.Equal(new[] { "Ada Byron", "Lin Wei" }, authors.Elements<CM.Author>().Select(a => a.Name!.Value));
        Assert.Equal("AB", authors.Elements<CM.Author>().First().Initials!.Value);

        var slidePart = doc.PresentationPart.SlideParts.Single();
        var part = slidePart.GetPartsOfType<PowerPointCommentPart>().Single();
        var rel = slidePart.Slide!.Descendants<CM.CommentRelationship>().Single();
        Assert.Equal(slidePart.GetIdOfPart(part), rel.Id!.Value);

        var comments = part.CommentList!.Elements<CM.Comment>().ToList();
        Assert.Equal(2, comments.Count);
        // The first is on the shape: its moniker carries the shape's id and creation id.
        var shape = slidePart.Slide.Descendants<P.Shape>().Single(s => s.NonVisualShapeProperties!.NonVisualDrawingProperties!.Name == "revenue");
        // Read back by name: the SDK parses oac:spMk inside oac:deMkLst as a generic element.
        var moniker = comments[0].Descendants().Single(e => e.LocalName == "spMk");
        Assert.Equal(shape.NonVisualShapeProperties!.NonVisualDrawingProperties!.Id!.Value.ToString(), moniker.GetAttribute("id", "").Value);
        Assert.Equal($"{{{Box.ToUpperInvariant()}}}", moniker.GetAttribute("creationId", "").Value);
        Assert.Single(comments[0].Descendants<CM.CommentReply>());
        // The second is on the slide, resolved, with two paragraphs.
        Assert.Equal(CM.CommentStatus.Resolved, comments[1].Status!.Value);
        Assert.Equal(2, comments[1].Descendants<DocumentFormat.OpenXml.Drawing.Paragraph>().Count());
    }

    [Fact]
    public void RejectsCommentsByUnknownAuthors()
    {
        Assert.Throws<ArgumentException>(() => Write(unknownAuthor: true));
    }
}
