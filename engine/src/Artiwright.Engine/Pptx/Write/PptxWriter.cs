using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using A = DocumentFormat.OpenXml.Drawing;
using Ap = DocumentFormat.OpenXml.ExtendedProperties;
using M = Artiwright.Model.V1;
using P = DocumentFormat.OpenXml.Presentation;

namespace Artiwright.Engine.Pptx.Write;

/// <summary>Converts an Artiwright Document (protobuf) into .pptx bytes.</summary>
public static class PptxWriter
{
    /// <summary>1280 x 720 px (16:9) in EMU.</summary>
    public const long DefaultSlideWidth = 12_192_000;
    public const long DefaultSlideHeight = 6_858_000;

    // ECMA-376: slide ids start at 256; master and layout ids share a space starting at 2^31.
    private const uint FirstSlideId = 256;
    private const uint MasterId = 2_147_483_648;

    public static byte[] Write(byte[] documentProto)
    {
        var document = M.Document.Parser.ParseFrom(documentProto);
        if (document.BodyCase != M.Document.BodyOneofCase.Presentation)
        {
            throw new ArgumentException("Document does not contain a presentation.", nameof(documentProto));
        }
        using var output = new MemoryStream();
        Write(document.Presentation, output);
        return output.ToArray();
    }

    public static void Write(M.Presentation model, Stream output)
    {
        var (width, height) = SlideSize(model.SlideSize);

        using var package = PresentationDocument.Create(output, PresentationDocumentType.Presentation);
        var presentationPart = package.AddPresentationPart();

        // Theme first, owned by the presentation, so it lands at ppt/theme/theme1.xml; the master shares it.
        var themePart = presentationPart.AddNewPart<ThemePart>();
        themePart.Theme = new A.Theme(Templates.Theme(ThemeValues.From(model.Theme)));
        var masterPart = presentationPart.AddNewPart<SlideMasterPart>();
        masterPart.AddPart(themePart);

        var pictures = new PictureWriter(model.Images.DistinctBy(i => i.Id).ToDictionary(i => i.Id));

        // Layouts (a single blank layout when the model defines none).
        var layouts = model.Layouts.Count > 0 ? model.Layouts : [new M.Layout { CreationId = "blank", Name = "Blank", Type = "blank" }];
        var layoutParts = new Dictionary<string, SlideLayoutPart>();
        var layoutIds = new P.SlideLayoutIdList();
        var layoutId = MasterId + 1;
        SlideLayoutPart? firstLayout = null;
        foreach (var layout in layouts)
        {
            var layoutPart = masterPart.AddNewPart<SlideLayoutPart>();
            layoutPart.AddPart(masterPart);
            LayoutCache.Write(layoutPart, layout, () => MasterWriter.Layout(layout, new PartWriter(layoutPart, pictures)));
            layoutIds.AppendChild(new P.SlideLayoutId { Id = layoutId++, RelationshipId = masterPart.GetIdOfPart(layoutPart) });
            if (layout.CreationId.Length > 0 && !layoutParts.TryAdd(layout.CreationId, layoutPart))
            {
                throw new ArgumentException($"Two layouts share the id '{layout.CreationId}'.");
            }
            firstLayout ??= layoutPart;
        }
        masterPart.SlideMaster = MasterWriter.Master(model.Master, layoutIds, new PartWriter(masterPart, pictures));

        // Notes master, only when some slide has speaker notes.
        NotesMasterPart? notesMaster = null;
        if (model.Slides.Any(s => s.Notes is { Paragraphs.Count: > 0 }))
        {
            notesMaster = presentationPart.AddNewPart<NotesMasterPart>();
            var notesTheme = notesMaster.AddNewPart<ThemePart>();
            notesTheme.Theme = new A.Theme(Templates.Theme(ThemeValues.From(model.Theme)));
            notesMaster.NotesMaster = new P.NotesMaster(Templates.NotesMaster);
        }

        // Comment authors, only when some slide has comments.
        var authorIds = model.Authors.Select(a => a.Id.ToLowerInvariant()).ToHashSet();
        if (model.Slides.Any(s => s.Comments.Count > 0))
        {
            CommentWriter.WriteAuthors(presentationPart, model.Authors);
        }

        // Slides.
        var slideIds = new P.SlideIdList();
        var slideId = FirstSlideId;
        foreach (var slide in model.Slides)
        {
            var slidePart = presentationPart.AddNewPart<SlidePart>();
            SlideLayoutPart? layoutPart = firstLayout;
            if (slide.LayoutId.Length > 0 && !layoutParts.TryGetValue(slide.LayoutId, out layoutPart))
            {
                throw new ArgumentException($"Slide uses layout '{slide.LayoutId}', which is not in the presentation's layouts.");
            }
            slidePart.AddPart(layoutPart!);
            var writer = new PartWriter(slidePart, pictures);
            slidePart.Slide = new P.Slide(
                writer.CommonSlideData(slide.Elements, slide.Background),
                new P.ColorMapOverride(new A.MasterColorMapping()));
            CreationIds.Stamp(slidePart.Slide, slide.CreationId);
            CommentWriter.WriteComments(slidePart, slide, slideId, authorIds);
            slideIds.AppendChild(new P.SlideId { Id = slideId++, RelationshipId = presentationPart.GetIdOfPart(slidePart) });

            if (notesMaster is not null && slide.Notes is { Paragraphs.Count: > 0 } notes)
            {
                var notesPart = slidePart.AddNewPart<NotesSlidePart>();
                notesPart.AddPart(notesMaster);
                notesPart.AddPart(slidePart);
                notesPart.NotesSlide = NotesSlide(notes, new PartWriter(notesPart, pictures));
            }
        }

        // presentation.xml children must follow the schema order.
        presentationPart.Presentation = new P.Presentation(
            new P.SlideMasterIdList(new P.SlideMasterId { Id = MasterId, RelationshipId = presentationPart.GetIdOfPart(masterPart) }));
        if (notesMaster is not null)
        {
            presentationPart.Presentation.AppendChild(new P.NotesMasterIdList(new P.NotesMasterId { Id = presentationPart.GetIdOfPart(notesMaster) }));
        }
        presentationPart.Presentation.Append(
            slideIds,
            new P.SlideSize { Cx = (int)width, Cy = (int)height },
            new P.NotesSize { Cx = 6_858_000, Cy = 9_144_000 },
            new P.DefaultTextStyle(Templates.DefaultTextStyle));
        presentationPart.Presentation.SaveSubsetFonts = true;

        presentationPart.AddNewPart<PresentationPropertiesPart>().PresentationProperties = new P.PresentationProperties();
        presentationPart.AddNewPart<ViewPropertiesPart>().ViewProperties =
            new P.ViewProperties(new P.GridSpacing { Cx = 76_200, Cy = 76_200 });
        presentationPart.AddNewPart<TableStylesPart>().TableStyleList =
            new A.TableStyleList { Default = "{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}" };

        package.AddExtendedFilePropertiesPart().Properties = new Ap.Properties(
            new Ap.Application("Artiwright"),
            new Ap.Slides(model.Slides.Count.ToString(System.Globalization.CultureInfo.InvariantCulture)));
        // Write docProps/core.xml directly; System.IO.Packaging's PackageProperties would use a .psmdcp part.
        using var core = new MemoryStream(System.Text.Encoding.UTF8.GetBytes(Templates.CoreProperties));
        package.AddCoreFilePropertiesPart().FeedData(core);
    }

    internal static P.NotesSlide NotesSlide(M.TextBody notes, PartWriter writer)
    {
        var tree = new P.ShapeTree(
            new P.NonVisualGroupShapeProperties(
                new P.NonVisualDrawingProperties { Id = 1U, Name = string.Empty },
                new P.NonVisualGroupShapeDrawingProperties(),
                new P.ApplicationNonVisualDrawingProperties()),
            new P.GroupShapeProperties(new A.TransformGroup()),
            new P.Shape(
                new P.NonVisualShapeProperties(
                    new P.NonVisualDrawingProperties { Id = 2U, Name = "Slide Image Placeholder 1" },
                    new P.NonVisualShapeDrawingProperties(new A.ShapeLocks { NoGrouping = true, NoRotation = true, NoChangeAspect = true }),
                    new P.ApplicationNonVisualDrawingProperties(new P.PlaceholderShape { Type = P.PlaceholderValues.SlideImage })),
                new P.ShapeProperties()),
            new P.Shape(
                new P.NonVisualShapeProperties(
                    new P.NonVisualDrawingProperties { Id = 3U, Name = "Notes Placeholder 2" },
                    new P.NonVisualShapeDrawingProperties(new A.ShapeLocks { NoGrouping = true }),
                    new P.ApplicationNonVisualDrawingProperties(new P.PlaceholderShape { Type = P.PlaceholderValues.Body, Index = 1U })),
                new P.ShapeProperties(),
                writer.Text.Body(notes, isTextBox: false)));
        return new P.NotesSlide(new P.CommonSlideData(tree), new P.ColorMapOverride(new A.MasterColorMapping()));
    }

    private static (long Width, long Height) SlideSize(M.Size? size)
    {
        if (size is null || size.Width == 0 || size.Height == 0)
        {
            return (DefaultSlideWidth, DefaultSlideHeight);
        }
        // PowerPoint accepts 1 to 56 inches per side.
        const long min = 914_400, max = 51_206_400;
        if (size.Width is < min or > max || size.Height is < min or > max)
        {
            throw new ArgumentOutOfRangeException(nameof(size), "Slide width and height must be between 96 px and 5376 px.");
        }
        return (size.Width, size.Height);
    }
}
