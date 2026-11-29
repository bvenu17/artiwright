using Artiwright.Engine.Common;
using System.Security.Cryptography;
using System.Text.RegularExpressions;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using Google.Protobuf;
using Artiwright.Engine.Pptx.Read;
using Artiwright.Engine.Pptx.Write;
using A = DocumentFormat.OpenXml.Drawing;
using M = Artiwright.Model.V1;
using P = DocumentFormat.OpenXml.Presentation;
using P14 = DocumentFormat.OpenXml.Office2010.PowerPoint;

namespace Artiwright.Engine.Pptx.Update;

/// <summary>
/// Saves an edited model back into the package it was read from. Parts and objects that did not
/// change stay byte for byte; changed objects are patched in place (TreePatcher); slides can be
/// added (on the deck's own layouts), duplicated, reordered and removed. Everything the model does
/// not cover (animations, transitions, SmartArt, media, custom XML, tags) is kept.
/// </summary>
public static partial class PptxUpdater
{
    public static byte[] Update(byte[] source, byte[] documentProto)
    {
        // A file with links to parts it lacks is updated without them; unedited, it comes back as it was.
        var asGiven = source;
        source = Packages.WithoutDanglingRelationships(source);
        var document = M.Document.Parser.ParseFrom(documentProto);
        if (document.BodyCase != M.Document.BodyOneofCase.Presentation)
        {
            throw new ArgumentException("Document does not contain a presentation.", nameof(documentProto));
        }
        // What the file holds now, read the same way the model was (unchanged means equal), from a
        // read-only copy: the editable package then loads, and re-saves, only the parts that change.
        var original = PptxReader.ReadPresentation(source);
        var slideIds = SlideIds(source);
        var stream = new MemoryStream();
        stream.Write(source);
        stream.Position = 0;
        using (var doc = OpenEditable(stream))
        {
            Update(doc, original, slideIds, document.Presentation);
        }
        // A template (.potx, .xltx) is saved as a document.
        var result = Packages.KeepUnchanged(source, stream.ToArray());
        return Packages.AsDocument(ReferenceEquals(result, source) ? asGiven : result);
    }

    /// <summary>The slide list as (slide id, relationship id, part) in order.</summary>
    private static List<(uint Id, string RelationshipId, string Uri)> SlideIds(byte[] source)
    {
        using var doc = PptxReader.Open(new MemoryStream(source, writable: false));
        var part = doc.PresentationPart!;
        return [.. (part.Presentation?.SlideIdList?.Elements<P.SlideId>() ?? [])
            .Where(s => s.Id?.Value is not null && s.RelationshipId?.Value is not null)
            .Select(s => (s.Id!.Value, s.RelationshipId!.Value!, part.GetPartById(s.RelationshipId!.Value!).Uri.ToString()))];
    }

    private static PresentationDocument OpenEditable(Stream stream)
    {
        try
        {
            // AutoSave writes back exactly the parts whose XML was loaded, which is the parts changed.
            var doc = PresentationDocument.Open(stream, true, new OpenSettings { AutoSave = true });
            return doc;
        }
        catch (Exception ex) when (ex is OpenXmlPackageException or InvalidDataException)
        {
            throw new ArgumentException($"The source file is not a presentation that can be updated: {ex.Message}", ex);
        }
    }

    private static void Update(PresentationDocument doc, M.Presentation original, List<(uint Id, string RelationshipId, string Uri)> slideIds, M.Presentation model)
    {
        var presentationPart = doc.PresentationPart ?? throw new ArgumentException("The source has no presentation part.");

        var pictures = new PictureWriter(model.Images.DistinctBy(i => i.Id).ToDictionary(i => i.Id));
        foreach (var image in doc.GetAllParts().OfType<ImagePart>())
        {
            pictures.Known(Hash(image), image);
        }

        Theme(presentationPart, original.Theme, model.Theme);
        Masters(presentationPart, original, model, pictures);
        Authors(presentationPart, original, model);

        var layoutParts = new Dictionary<string, SlideLayoutPart>();
        foreach (var layout in model.Layouts)
        {
            if (layout.Source.Length > 0 && Part(presentationPart, layout.Source) is SlideLayoutPart lp) layoutParts[layout.CreationId] = lp;
        }
        Slides(presentationPart, original, slideIds, model, pictures, layoutParts);
    }

    private static string Hash(ImagePart image)
    {
        using var s = image.GetStream(FileMode.Open, FileAccess.Read);
        return Convert.ToHexStringLower(SHA256.HashData(s));
    }

    private static OpenXmlPart? Part(OpenXmlPart from, string uri)
    {
        var target = new Uri(uri, UriKind.Relative);
        var seen = new HashSet<OpenXmlPart>();
        var queue = new Queue<OpenXmlPart>([from]);
        while (queue.Count > 0)
        {
            var p = queue.Dequeue();
            if (!seen.Add(p)) continue;
            if (p.Uri == target) return p;
            foreach (var child in p.Parts) queue.Enqueue(child.OpenXmlPart);
        }
        return null;
    }

    // ---------------------------------------------------------------- theme, masters, layouts

    private static void Theme(PresentationPart presentation, M.Theme? original, M.Theme? model)
    {
        if (model is null || Equals(original, model)) return;
        var theme = presentation.SlideMasterParts.FirstOrDefault()?.ThemePart?.Theme;
        if (theme?.ThemeElements is not { } elements) return;
        var (oc, mc) = (original?.Colors ?? new M.ThemeColors(), model.Colors ?? new M.ThemeColors());
        if (elements.ColorScheme is { } scheme)
        {
            void Slot(A.Color2Type? slot, string before, string after)
            {
                if (slot is null || before == after || after.Length != 6) return;
                slot.RemoveAllChildren();
                slot.AppendChild(new A.RgbColorModelHex { Val = after.ToUpperInvariant() });
            }
            Slot(scheme.Dark1Color, oc.Dk1, mc.Dk1);
            Slot(scheme.Light1Color, oc.Lt1, mc.Lt1);
            Slot(scheme.Dark2Color, oc.Dk2, mc.Dk2);
            Slot(scheme.Light2Color, oc.Lt2, mc.Lt2);
            Slot(scheme.Accent1Color, oc.Accent1, mc.Accent1);
            Slot(scheme.Accent2Color, oc.Accent2, mc.Accent2);
            Slot(scheme.Accent3Color, oc.Accent3, mc.Accent3);
            Slot(scheme.Accent4Color, oc.Accent4, mc.Accent4);
            Slot(scheme.Accent5Color, oc.Accent5, mc.Accent5);
            Slot(scheme.Accent6Color, oc.Accent6, mc.Accent6);
            Slot(scheme.Hyperlink, oc.Hlink, mc.Hlink);
            Slot(scheme.FollowedHyperlinkColor, oc.FolHlink, mc.FolHlink);
        }
        var (of, mf) = (original?.Fonts ?? new M.ThemeFonts(), model.Fonts ?? new M.ThemeFonts());
        if (elements.FontScheme is { } fonts)
        {
            if (mf.MajorLatin != of.MajorLatin && mf.MajorLatin.Length > 0 && fonts.MajorFont?.LatinFont is { } majorLatin) majorLatin.Typeface = mf.MajorLatin;
            if (mf.MinorLatin != of.MinorLatin && mf.MinorLatin.Length > 0 && fonts.MinorFont?.LatinFont is { } minorLatin) minorLatin.Typeface = mf.MinorLatin;
        }
        theme.Save();
    }

    private static void Masters(PresentationPart presentation, M.Presentation original, M.Presentation model, PictureWriter pictures)
    {
        var originals = new List<M.Master>();
        if (original.Master is not null) originals.Add(original.Master);
        originals.AddRange(original.AdditionalMasters);
        var models = new List<M.Master>();
        if (model.Master is not null) models.Add(model.Master);
        models.AddRange(model.AdditionalMasters);
        foreach (var m in models.Where(m => m.Source.Length > 0))
        {
            var o = originals.FirstOrDefault(x => x.Source == m.Source);
            if (o is null || o.Equals(m) || Part(presentation, m.Source) is not SlideMasterPart part || part.SlideMaster?.CommonSlideData is not { } data) continue;
            if (!o.Elements.SequenceEqual(m.Elements) && data.ShapeTree is { } tree)
            {
                new TreePatcher(part, pictures, tree).Patch(tree, o.Elements, m.Elements);
            }
            if (!Equals(o.Background, m.Background)) Background(data, m.Background, new PartWriter(part, pictures));
            part.SlideMaster.Save();
        }
        foreach (var l in model.Layouts.Where(l => l.Source.Length > 0))
        {
            var o = original.Layouts.FirstOrDefault(x => x.Source == l.Source);
            if (o is null || o.Equals(l) || Part(presentation, l.Source) is not SlideLayoutPart part || part.SlideLayout?.CommonSlideData is not { } data) continue;
            if (!o.Elements.SequenceEqual(l.Elements) && data.ShapeTree is { } tree)
            {
                new TreePatcher(part, pictures, tree).Patch(tree, o.Elements, l.Elements);
            }
            if (!Equals(o.Background, l.Background)) Background(data, l.Background, new PartWriter(part, pictures));
            if (l.Name != o.Name) data.Name = l.Name;
            part.SlideLayout.Save();
        }
    }

    private static void Background(P.CommonSlideData data, M.Background? background, PartWriter writer)
    {
        data.Background?.Remove();
        if (writer.PartBackground(background) is { } bg) data.InsertAt(bg, 0);
    }

    private static void Authors(PresentationPart presentation, M.Presentation original, M.Presentation model)
    {
        if (original.Authors.SequenceEqual(model.Authors)) return;
        foreach (var part in presentation.GetPartsOfType<PowerPointAuthorsPart>().ToList()) presentation.DeletePart(part);
        if (model.Authors.Count > 0) CommentWriter.WriteAuthors(presentation, model.Authors);
    }

    // ---------------------------------------------------------------- slides

    private static void Slides(PresentationPart presentation, M.Presentation original, List<(uint Id, string RelationshipId, string Uri)> slideIds,
        M.Presentation model, PictureWriter pictures, Dictionary<string, SlideLayoutPart> layouts)
    {
        var byUri = new Dictionary<string, (uint Id, string RelationshipId, SlidePart Part, M.Slide Original)>();
        foreach (var (id, rid, uri) in slideIds)
        {
            var o = original.Slides.FirstOrDefault(s => s.Source == uri);
            if (o is not null && presentation.GetPartById(rid) is SlidePart sp) byUri[uri] = (id, rid, sp, o);
        }
        var nextSlideId = slideIds.Select(x => x.Id).DefaultIfEmpty(255u).Max() + 1;
        var authorIds = model.Authors.Select(a => a.Id.ToLowerInvariant()).ToHashSet();

        // Copies for duplicated slides are made first, from the parts as they are in the file,
        // before any edit loads and changes them.
        var copies = new Dictionary<string, Queue<SlidePart>>();
        var seen = new HashSet<string>();
        foreach (var slide in model.Slides)
        {
            if (slide.Source.Length == 0 || !byUri.TryGetValue(slide.Source, out var source) || seen.Add(slide.Source)) continue;
            if (!copies.TryGetValue(slide.Source, out var queue)) copies[slide.Source] = queue = new Queue<SlidePart>();
            queue.Enqueue(PartCloner.Slide(presentation, source.Part));
        }

        var order = new List<(uint Id, string RelationshipId, uint? OldId)>();
        var kept = new HashSet<string>();
        foreach (var slide in model.Slides)
        {
            if (slide.Source.Length > 0 && byUri.TryGetValue(slide.Source, out var source))
            {
                if (kept.Add(slide.Source))
                {
                    if (!slide.Equals(source.Original)) Slide(presentation, source.Part, source.Original, slide, pictures, layouts, source.Id, authorIds);
                    order.Add((source.Id, source.RelationshipId, source.Id));
                }
                else
                {
                    // A duplicate: a copy of the source slide, then edited like any other.
                    var copy = copies[slide.Source].Dequeue();
                    var id = nextSlideId++;
                    Slide(presentation, copy, source.Original, slide, pictures, layouts, id, authorIds, fresh: true);
                    order.Add((id, presentation.GetIdOfPart(copy), source.Id));
                }
            }
            else
            {
                var part = NewSlide(presentation, slide, pictures, layouts, nextSlideId, authorIds);
                order.Add((nextSlideId++, presentation.GetIdOfPart(part), null));
            }
        }

        // presentation.xml changes only when the slide list does.
        if (order.Select(o => o.Id).SequenceEqual(slideIds.Select(s => s.Id))) return;

        var p = presentation.Presentation ?? throw new InvalidDataException("The package has no presentation part content.");
        foreach (var (uri, s) in byUri)
        {
            if (kept.Contains(uri)) continue;
            CustomShows(p, s.RelationshipId);
            presentation.DeletePart(s.Part);
        }
        var idList = p.SlideIdList ??= new P.SlideIdList();
        idList.RemoveAllChildren();
        foreach (var (id, rid, _) in order) idList.AppendChild(new P.SlideId { Id = id, RelationshipId = rid });
        Sections(p, order);
        p.Save();
    }

    /// <summary>Applies a model slide's changes to its part.</summary>
    private static void Slide(PresentationPart presentation, SlidePart part, M.Slide original, M.Slide model, PictureWriter pictures,
        Dictionary<string, SlideLayoutPart> layouts, uint slideId, IReadOnlySet<string> authorIds, bool fresh = false)
    {
        var sld = part.Slide ?? throw new InvalidDataException("A slide part has no slide.");
        var data = sld.CommonSlideData ??= new P.CommonSlideData(new P.ShapeTree());
        var tree = data.ShapeTree ??= new P.ShapeTree();
        var patcher = new TreePatcher(part, pictures, tree);
        if (!original.Elements.SequenceEqual(model.Elements)) patcher.Patch(tree, original.Elements, model.Elements);
        if (!Equals(original.Background, model.Background)) Background(data, model.Background, patcher.Writer);
        if (original.Hidden != model.Hidden) sld.Show = model.Hidden ? false : null;
        if (original.HideMasterShapes != model.HideMasterShapes) sld.ShowMasterShapes = model.HideMasterShapes ? false : null;
        if (fresh || original.CreationId != model.CreationId) CreationIds.Stamp(sld, model.CreationId);
        if (model.LayoutId != original.LayoutId && layouts.TryGetValue(model.LayoutId, out var layout))
        {
            if (part.SlideLayoutPart is { } old) part.DeletePart(old);
            part.AddPart(layout);
        }
        if (!Equals(original.Notes, model.Notes)) Notes(presentation, part, original.Notes, model.Notes, pictures);
        if (fresh || !original.Comments.SequenceEqual(model.Comments))
        {
            foreach (var c in part.GetPartsOfType<PowerPointCommentPart>().ToList()) part.DeletePart(c);
            foreach (var ext in sld.Descendants<P.SlideExtension>().Where(e => e.Uri == "{6950BFC3-D8DA-4A85-94F7-54DA5524770B}").ToList()) ext.Remove();
            if (sld.GetFirstChild<P.SlideExtensionList>() is { HasChildren: false } emptyList) emptyList.Remove();
            CommentWriter.WriteComments(part, model, slideId, authorIds);
        }
        PruneRelationships(part);
        sld.Save();
    }

    private static SlidePart NewSlide(PresentationPart presentation, M.Slide model, PictureWriter pictures, Dictionary<string, SlideLayoutPart> layouts, uint slideId, IReadOnlySet<string> authorIds)
    {
        var part = presentation.AddNewPart<SlidePart>();
        var layout = model.LayoutId.Length > 0 && layouts.TryGetValue(model.LayoutId, out var l) ? l
            : layouts.Values.FirstOrDefault() ?? presentation.SlideMasterParts.First().SlideLayoutParts.First();
        part.AddPart(layout);
        var writer = new PartWriter(part, pictures);
        part.Slide = new P.Slide(writer.CommonSlideData(model.Elements, model.Background), new P.ColorMapOverride(new A.MasterColorMapping()));
        if (model.Hidden) part.Slide.Show = false;
        if (model.HideMasterShapes) part.Slide.ShowMasterShapes = false;
        CreationIds.Stamp(part.Slide, model.CreationId);
        CommentWriter.WriteComments(part, model, slideId, authorIds);
        if (model.Notes is { Paragraphs.Count: > 0 }) Notes(presentation, part, null, model.Notes, pictures);
        part.Slide.Save();
        return part;
    }

    /// <summary>Speaker notes: the notes page's body text, patched; a notes page is added when there is none.</summary>
    private static void Notes(PresentationPart presentation, SlidePart slide, M.TextBody? original, M.TextBody? model, PictureWriter pictures)
    {
        var notesPart = slide.NotesSlidePart;
        if (notesPart is null)
        {
            if (model is not { Paragraphs.Count: > 0 }) return;
            var master = presentation.NotesMasterPart ?? AddNotesMaster(presentation);
            notesPart = slide.AddNewPart<NotesSlidePart>();
            notesPart.AddPart(master);
            notesPart.AddPart(slide);
            notesPart.NotesSlide = PptxWriter.NotesSlide(model, new PartWriter(notesPart, pictures));
            notesPart.NotesSlide.Save();
            return;
        }
        var body = notesPart.NotesSlide?.CommonSlideData?.ShapeTree?.Elements<P.Shape>()
            .FirstOrDefault(s => s.NonVisualShapeProperties?.ApplicationNonVisualDrawingProperties?.PlaceholderShape?.Type?.InnerText == "body");
        if (body is null) return;
        var writer = new PartWriter(notesPart, pictures);
        if (body.TextBody is { } text) TextPatcher.Patch(text, original, model ?? new M.TextBody(), writer.Text, isTextBox: false);
        else body.AppendChild(writer.Text.Body(model, isTextBox: false));
        notesPart.NotesSlide!.Save();
    }

    private static NotesMasterPart AddNotesMaster(PresentationPart presentation)
    {
        var master = presentation.AddNewPart<NotesMasterPart>();
        var theme = master.AddNewPart<ThemePart>();
        theme.Theme = new A.Theme(Templates.Theme(ThemeValues.From(null)));
        master.NotesMaster = new P.NotesMaster(Templates.NotesMaster);
        var p = presentation.Presentation ?? throw new InvalidDataException("The package has no presentation part content.");
        if (p.NotesMasterIdList is null)
        {
            var list = new P.NotesMasterIdList(new P.NotesMasterId { Id = presentation.GetIdOfPart(master) });
            if (p.SlideMasterIdList is { } masters) masters.InsertAfterSelf(list);
            else p.PrependChild(list);
        }
        return master;
    }

    /// <summary>Removes relationships to images and charts that nothing in the part's XML names any more.</summary>
    private static void PruneRelationships(OpenXmlPart part)
    {
        var xml = part.RootElement?.OuterXml ?? "";
        var named = RelationshipIds().Matches(xml).Select(m => m.Groups[1].Value).ToHashSet();
        foreach (var rel in part.Parts.ToList())
        {
            if (rel.OpenXmlPart is ImagePart or ChartPart or ExtendedChartPart && !named.Contains(rel.RelationshipId))
            {
                part.DeletePart(rel.RelationshipId);
            }
        }
        foreach (var link in part.HyperlinkRelationships.ToList())
        {
            if (!named.Contains(link.Id)) part.DeleteReferenceRelationship(link);
        }
    }

    [GeneratedRegex("""r:(?:id|embed|link|pict|dm|lo|qs|cs)="([^"]+)"|\b(?:relId|r:id)="([^"]+)" """)]
    private static partial Regex RelationshipIds();

    /// <summary>Keeps custom shows from naming deleted slides.</summary>
    private static void CustomShows(P.Presentation p, string relationshipId)
    {
        foreach (var entry in p.Descendants<P.SlideListEntry>().Where(e => e.Id?.Value == relationshipId).ToList()) entry.Remove();
    }

    /// <summary>
    /// Sections (p14:sectionLst) list slides by id. New slides join the section of the slide before
    /// them; removed ones leave; a section is kept even when it ends up empty.
    /// </summary>
    private static void Sections(P.Presentation p, List<(uint Id, string RelationshipId, uint? OldId)> order)
    {
        var list = p.Descendants<P14.SectionList>().FirstOrDefault();
        if (list is null) return;
        var sections = list.Elements<P14.Section>().ToList();
        var sectionOf = new Dictionary<uint, P14.Section>();
        foreach (var section in sections)
        {
            foreach (var entry in section.Descendants<P14.SectionSlideIdListEntry>())
            {
                if (entry.Id?.Value is { } id) sectionOf[id] = section;
            }
        }
        foreach (var section in sections) section.SectionSlideIdList?.RemoveAllChildren();
        // A section's slides must be contiguous and sections stay in order: a slide moved before
        // its section's start stays in the section it lands in.
        var at = 0;
        foreach (var (slideId, _, oldId) in order)
        {
            if (oldId is { } old && sectionOf.TryGetValue(old, out var s)) at = Math.Max(at, sections.IndexOf(s));
            var current = sections.ElementAtOrDefault(at);
            if (current is null) continue;
            var ids = current.SectionSlideIdList ??= new P14.SectionSlideIdList();
            ids.AppendChild(new P14.SectionSlideIdListEntry { Id = slideId });
        }
    }
}
