using DocumentFormat.OpenXml.Packaging;
using Google.Protobuf;
using Artiwright.Engine.Pptx.Write;
using Artiwright.Engine.Validation;
using A = DocumentFormat.OpenXml.Drawing;
using M = Artiwright.Model.V1;
using P = DocumentFormat.OpenXml.Presentation;

namespace Artiwright.Engine.Tests;

/// <summary>Groups, connectors and speaker notes.</summary>
public class StructureTests
{
    private const long Px = 9525;

    private static M.Element Box(string id, int x, int y) => new()
    {
        CreationId = id,
        Name = id,
        Frame = new M.Rect { X = x * Px, Y = y * Px, Width = 200 * Px, Height = 100 * Px },
        Shape = new M.Shape { Preset = "rect", Fill = new M.Fill { Solid = new M.SolidFill { Color = new M.Color { Rgb = "DBEAFE" } } } },
    };

    private static M.Document Deck()
    {
        var slide = new M.Slide { CreationId = "s1" };
        // Connector first: it glues to shapes that appear later in the tree.
        slide.Elements.Add(new M.Element
        {
            CreationId = "link",
            Name = "a-to-b",
            Frame = new M.Rect { X = 300 * Px, Y = 150 * Px, Width = 200 * Px, Height = 100 * Px },
            Connector = new M.Connector
            {
                Preset = "bentConnector3",
                Line = new M.Line { Width = 2 * Px, Tail = new M.LineEnd { Type = "triangle" } },
                Start = new M.ConnectionEnd { ElementId = "a", Site = 3 },
                End = new M.ConnectionEnd { ElementId = "b", Site = 1 },
            },
        });
        slide.Elements.Add(Box("a", 100, 100));
        slide.Elements.Add(Box("b", 500, 200));
        slide.Elements.Add(new M.Element
        {
            CreationId = "g",
            Name = "legend",
            Frame = new M.Rect { X = 100 * Px, Y = 400 * Px, Width = 600 * Px, Height = 100 * Px },
            Group = new M.Group { Children = { Box("g1", 100, 400), Box("g2", 500, 400) } },
        });
        slide.Notes = new M.TextBody { Paragraphs = { new M.Paragraph { Runs = { new M.Run { Text = "Open with the customer problem." } } } } };

        var plain = new M.Slide { CreationId = "s2" };
        plain.Elements.Add(Box("c", 100, 100));
        return new M.Document { Presentation = new M.Presentation { Slides = { slide, plain } } };
    }

    private static PresentationDocument Open() => PresentationDocument.Open(new MemoryStream(PptxWriter.Write(Deck().ToByteArray())), false);

    [Fact]
    public void StructureDeckPassesOpenXmlValidator()
    {
        var report = PackageValidator.Validate(PptxWriter.Write(Deck().ToByteArray()), DocumentKind.Presentation);
        Assert.True(report.Valid, string.Join("\n", report.Issues.Select(i => $"{i.Code} {i.Part} {i.Path}: {i.Message}")));
    }

    [Fact]
    public void GluesConnectorsToShapesById()
    {
        using var doc = Open();
        var slide = doc.PresentationPart!.SlideParts.First(s => s.NotesSlidePart is not null).Slide!;
        var ids = slide.Descendants<P.NonVisualDrawingProperties>().ToDictionary(p => p.Name!.Value!, p => p.Id!.Value);
        var cxn = Assert.Single(slide.Descendants<P.ConnectionShape>());
        var drawing = cxn.NonVisualConnectionShapeProperties!.NonVisualConnectorShapeDrawingProperties!;
        Assert.Equal(ids["a"], drawing.StartConnection!.Id!.Value);
        Assert.Equal(3u, drawing.StartConnection.Index!.Value);
        Assert.Equal(ids["b"], drawing.EndConnection!.Id!.Value);
        Assert.Equal(A.ShapeTypeValues.BentConnector3, cxn.ShapeProperties!.GetFirstChild<A.PresetGeometry>()!.Preset!.Value);
        Assert.Equal(ids.Count, ids.Values.Distinct().Count());
    }

    [Fact]
    public void WritesGroupsWithChildSpaceEqualToFrame()
    {
        using var doc = Open();
        var slide = doc.PresentationPart!.SlideParts.First(s => s.NotesSlidePart is not null).Slide!;
        var group = Assert.Single(slide.CommonSlideData!.ShapeTree!.Elements<P.GroupShape>());
        Assert.Equal(2, group.Elements<P.Shape>().Count());
        var xfrm = group.GroupShapeProperties!.TransformGroup!;
        Assert.Equal(xfrm.Offset!.X!.Value, xfrm.ChildOffset!.X!.Value);
        Assert.Equal(xfrm.Extents!.Cx!.Value, xfrm.ChildExtents!.Cx!.Value);
    }

    [Fact]
    public void WritesSpeakerNotesOnlyWhereNeeded()
    {
        using var doc = Open();
        var presentation = doc.PresentationPart!;
        Assert.NotNull(presentation.NotesMasterPart);
        Assert.NotNull(presentation.Presentation!.NotesMasterIdList);
        var withNotes = presentation.SlideParts.Where(s => s.NotesSlidePart is not null).ToList();
        var notes = Assert.Single(withNotes).NotesSlidePart!;
        Assert.Contains("customer problem", notes.NotesSlide!.InnerText);
        Assert.NotNull(notes.NotesMasterPart);
    }

    [Fact]
    public void StoresCreationIdsWherePowerPointKeepsThem()
    {
        var deck = Deck();
        var guid = Guid.NewGuid().ToString();
        deck.Presentation.Slides[1].Elements[0].CreationId = guid;
        deck.Presentation.Slides[1].CreationId = "slide-two";
        var bytes = PptxWriter.Write(deck.ToByteArray());
        Assert.True(PackageValidator.Validate(bytes, DocumentKind.Presentation).Valid);

        using var doc = PresentationDocument.Open(new MemoryStream(bytes), false);
        var slide = doc.PresentationPart!.SlideParts.Single(s => s.NotesSlidePart is null).Slide!;
        var stored = Assert.Single(slide.Descendants<DocumentFormat.OpenXml.Office2016.Drawing.CreationId>());
        Assert.Equal(Guid.Parse(guid), Guid.Parse(stored.Id!.Value!));
        var slideId = Assert.Single(slide.Descendants<DocumentFormat.OpenXml.Office2010.PowerPoint.CreationId>());
        Assert.Equal(CreationIds.SlideValue("slide-two"), slideId.Val!.Value);
        // Ids that are not GUIDs (the test deck's "a", "b", …) are not stored.
        var first = doc.PresentationPart.SlideParts.Single(s => s.NotesSlidePart is not null).Slide!;
        Assert.Empty(first.Descendants<DocumentFormat.OpenXml.Office2016.Drawing.CreationId>());
    }

    [Fact]
    public void OmitsTheNotesMasterWhenNoSlideHasNotes()
    {
        var deck = Deck();
        deck.Presentation.Slides[0].Notes = null;
        using var doc = PresentationDocument.Open(new MemoryStream(PptxWriter.Write(deck.ToByteArray())), false);
        Assert.Null(doc.PresentationPart!.NotesMasterPart);
        Assert.Null(doc.PresentationPart.Presentation!.NotesMasterIdList);
    }
}
