using DocumentFormat.OpenXml.Packaging;

namespace Artiwright.Engine.Pptx.Update;

/// <summary>
/// Copies a slide part for a duplicated slide: its XML, its layout, shared images and media, and
/// copies of the parts that belong to one slide only (charts with their workbooks, SmartArt,
/// notes). Comments are not copied; the updater writes the model's comments for the copy.
/// </summary>
internal static class PartCloner
{
    public static SlidePart Slide(PresentationPart presentation, SlidePart source)
    {
        var copy = presentation.AddNewPart<SlidePart>();
        CopyStream(source, copy);
        Relationships(source, copy, slideCopy: copy);
        return copy;
    }

    private static void CopyStream(OpenXmlPart from, OpenXmlPart to)
    {
        using var input = from.GetStream(FileMode.Open, FileAccess.Read);
        to.FeedData(input);
    }

    private static void Relationships(OpenXmlPart source, OpenXmlPart copy, SlidePart slideCopy)
    {
        foreach (var rel in source.Parts)
        {
            switch (rel.OpenXmlPart)
            {
                case PowerPointCommentPart:
                    break;
                case SlideLayoutPart or SlideMasterPart or NotesMasterPart or ImagePart or ThemePart:
                    copy.AddPart(rel.OpenXmlPart, rel.RelationshipId);
                    break;
                case SlidePart:
                    // A notes page points back at its slide: at the copy.
                    copy.AddPart(slideCopy, rel.RelationshipId);
                    break;
                default:
                    var child = Clone(rel.OpenXmlPart, copy, rel.RelationshipId);
                    if (child is not null) Relationships(rel.OpenXmlPart, child, slideCopy);
                    break;
            }
        }
        foreach (var ext in source.ExternalRelationships) copy.AddExternalRelationship(ext.RelationshipType, ext.Uri, ext.Id);
        foreach (var link in source.HyperlinkRelationships) copy.AddHyperlinkRelationship(link.Uri, link.IsExternal, link.Id);
        // Video and audio on a slide point at media parts shared by the package.
        if (copy is not SlidePart slide) return;
        foreach (var data in source.DataPartReferenceRelationships)
        {
            switch (data)
            {
                case VideoReferenceRelationship video:
                    slide.AddVideoReferenceRelationship((MediaDataPart)video.DataPart, video.Id);
                    break;
                case AudioReferenceRelationship audio:
                    slide.AddAudioReferenceRelationship((MediaDataPart)audio.DataPart, audio.Id);
                    break;
                case MediaReferenceRelationship media:
                    slide.AddMediaReferenceRelationship((MediaDataPart)media.DataPart, media.Id);
                    break;
            }
        }
    }

    /// <summary>A new part of the same kind under <paramref name="parent"/>, with the same content.</summary>
    private static OpenXmlPart? Clone(OpenXmlPart source, OpenXmlPart parent, string relationshipId)
    {
        OpenXmlPart part;
        try
        {
            part = source switch
            {
                NotesSlidePart => parent.AddNewPart<NotesSlidePart>(relationshipId),
                ChartPart => parent.AddNewPart<ChartPart>(relationshipId),
                ExtendedChartPart => parent.AddNewPart<ExtendedChartPart>(relationshipId),
                EmbeddedPackagePart e => parent.AddNewPart<EmbeddedPackagePart>(e.ContentType, relationshipId),
                ChartStylePart => parent.AddNewPart<ChartStylePart>(relationshipId),
                ChartColorStylePart => parent.AddNewPart<ChartColorStylePart>(relationshipId),
                DiagramDataPart => parent.AddNewPart<DiagramDataPart>(relationshipId),
                DiagramLayoutDefinitionPart => parent.AddNewPart<DiagramLayoutDefinitionPart>(relationshipId),
                DiagramStylePart => parent.AddNewPart<DiagramStylePart>(relationshipId),
                DiagramColorsPart => parent.AddNewPart<DiagramColorsPart>(relationshipId),
                DiagramPersistLayoutPart => parent.AddNewPart<DiagramPersistLayoutPart>(relationshipId),
                _ => null!,
            };
        }
        catch (Exception ex) when (ex is InvalidOperationException or ArgumentException or OpenXmlPackageException)
        {
            part = null!;
        }
        if (part is null)
        {
            // Anything else (tags, VML, custom parts) is shared rather than copied.
            parent.AddPart(source, relationshipId);
            return null;
        }
        CopyStream(source, part);
        return part;
    }
}
