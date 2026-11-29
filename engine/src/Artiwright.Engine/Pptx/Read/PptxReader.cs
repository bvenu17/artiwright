using Artiwright.Engine.Common;
using System.Globalization;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using Google.Protobuf;
using A = DocumentFormat.OpenXml.Drawing;
using A16 = DocumentFormat.OpenXml.Office2016.Drawing;
using CM = DocumentFormat.OpenXml.Office2021.PowerPoint.Comment;
using M = Artiwright.Model.V1;
using P = DocumentFormat.OpenXml.Presentation;

namespace Artiwright.Engine.Pptx.Read;

/// <summary>
/// Reads a .pptx (or .potx) into the Artiwright document model. Every slide, layout, master and
/// object records where it came from (source), so edits can be saved back into the same package
/// by the updater, keeping everything the model does not cover.
/// </summary>
public static class PptxReader
{
    public static byte[] Read(byte[] file)
    {
        var document = new M.Document { SchemaVersion = 1, Presentation = ReadPresentation(file) };
        return document.ToByteArray();
    }

    public static M.Presentation ReadPresentation(byte[] file)
    {
        using var stream = new MemoryStream(Packages.WithoutDanglingRelationships(file), writable: false);
        using var doc = Open(stream);
        return ReadPresentation(doc);
    }

    /// <summary>Opens a presentation or a template (.potx) read-only.</summary>
    internal static PresentationDocument Open(Stream stream)
    {
        try
        {
            return PresentationDocument.Open(stream, false, new OpenSettings { AutoSave = false });
        }
        catch (OpenXmlPackageException ex)
        {
            throw new ArgumentException($"This file is not a PowerPoint presentation that can be opened: {ex.Message}", ex);
        }
        catch (InvalidDataException ex)
        {
            throw new ArgumentException("This file is not a PowerPoint presentation (it is not a valid zip package).", ex);
        }
    }

    internal static M.Presentation ReadPresentation(PresentationDocument doc)
    {
        var presentationPart = doc.PresentationPart ?? throw new ArgumentException("The file has no presentation part.");
        var presentation = presentationPart.Presentation ?? throw new ArgumentException("The presentation part is empty.");
        var result = new M.Presentation();
        if (presentation.SlideSize is { Cx.Value: var cx, Cy.Value: var cy })
        {
            result.SlideSize = new M.Size { Width = cx, Height = cy };
        }

        var images = new ImageCatalog();
        var used = new HashSet<string>();
        var tableStyles = TableStyles.Read(presentationPart.TableStylesPart);

        // Masters in order, with their themes and layouts.
        var masterParts = (presentation.SlideMasterIdList?.Elements<P.SlideMasterId>() ?? [])
            .Select(id => id.RelationshipId?.Value is { } rid ? presentationPart.GetPartById(rid) as SlideMasterPart : null)
            .Where(p => p is not null).Cast<SlideMasterPart>().ToList();
        var layoutIds = new Dictionary<Uri, string>();
        var themes = new Dictionary<Uri, ThemeInfo>();
        var layoutThemes = new Dictionary<Uri, ThemeInfo>();
        ThemeInfo? firstTheme = null;
        foreach (var masterPart in masterParts)
        {
            var theme = ThemeInfo.Read(masterPart.ThemePart).WithColorMap(masterPart.SlideMaster?.ColorMap);
            firstTheme ??= theme;
            themes[masterPart.Uri] = theme;
            var reader = Readers(masterPart, theme, images, tableStyles, used);
            var master = Master(masterPart, reader);
            if (result.Master is null)
            {
                result.Master = master;
                result.Theme = theme.Model.Clone();
            }
            else
            {
                master.Theme = theme.Model.Clone();
                result.AdditionalMasters.Add(master);
            }
            foreach (var layoutId in masterPart.SlideMaster?.SlideLayoutIdList?.Elements<P.SlideLayoutId>() ?? [])
            {
                if (layoutId.RelationshipId?.Value is not { } rid || masterPart.GetPartById(rid) is not SlideLayoutPart layoutPart) continue;
                // A layout may map the theme's colors its own way (the dark variants of a theme).
                var layoutTheme = theme.WithOverride(layoutPart.SlideLayout?.ColorMapOverride, out var mapped);
                layoutThemes[layoutPart.Uri] = layoutTheme;
                var layout = Layout(layoutPart, Readers(layoutPart, layoutTheme, images, tableStyles, used), master.CreationId);
                if (mapped) layout.ColorMap = layoutTheme.ExplicitColorMap();
                layoutIds[layoutPart.Uri] = layout.CreationId;
                result.Layouts.Add(layout);
            }
        }
        firstTheme ??= ThemeInfo.Read((A.Theme?)null);
        if (presentation.DefaultTextStyle is { } defaults)
        {
            result.DefaultTextStyle.AddRange(Readers(presentationPart, firstTheme, images, tableStyles, used).Text.Levels(defaults));
        }

        // Embedded fonts, for previews; the file keeps them as they are.
        foreach (var font in presentation.EmbeddedFontList?.Elements<P.EmbeddedFont>() ?? [])
        {
            byte[] Data(string? id)
            {
                if (id is null || !presentationPart.TryGetPartById(id, out var part)) return [];
                using var stream = part.GetStream(FileMode.Open, FileAccess.Read);
                using var copy = new MemoryStream();
                stream.CopyTo(copy);
                return copy.ToArray();
            }
            var embedded = new M.EmbeddedFont
            {
                Typeface = font.Font?.Typeface?.Value ?? "",
                Regular = Google.Protobuf.ByteString.CopyFrom(Data(font.RegularFont?.Id?.Value)),
                Bold = Google.Protobuf.ByteString.CopyFrom(Data(font.BoldFont?.Id?.Value)),
                Italic = Google.Protobuf.ByteString.CopyFrom(Data(font.ItalicFont?.Id?.Value)),
                BoldItalic = Google.Protobuf.ByteString.CopyFrom(Data(font.BoldItalicFont?.Id?.Value)),
            };
            if (embedded.Typeface.Length > 0) result.EmbeddedFonts.Add(embedded);
        }

        // Comment authors (modern comments).
        if (presentationPart.GetPartsOfType<PowerPointAuthorsPart>().FirstOrDefault()?.AuthorList is { } authors)
        {
            foreach (var a in authors.Elements<CM.Author>())
            {
                result.Authors.Add(new M.CommentAuthor
                {
                    Id = Guid(a.Id?.Value),
                    Name = a.Name?.Value ?? "",
                    Initials = a.Initials?.Value ?? "",
                    UserId = a.UserId?.Value ?? "",
                    ProviderId = a.ProviderId?.Value ?? "",
                });
            }
        }

        // Slides in order.
        foreach (var slideId in presentation.SlideIdList?.Elements<P.SlideId>() ?? [])
        {
            if (slideId.RelationshipId?.Value is not { } rid || presentationPart.GetPartById(rid) is not SlidePart slidePart) continue;
            var layoutPart = slidePart.SlideLayoutPart;
            var masterUri = layoutPart?.SlideMasterPart?.Uri;
            var theme = layoutPart is not null && layoutThemes.TryGetValue(layoutPart.Uri, out var lt)
                ? lt
                : masterUri is not null && themes.TryGetValue(masterUri, out var t) ? t : firstTheme;
            theme = theme.WithOverride(slidePart.Slide?.ColorMapOverride, out var slideMapped);
            var slide = Slide(slidePart, Readers(slidePart, theme, images, tableStyles, used), slideId.Id?.Value ?? 0);
            if (slideMapped) slide.ColorMap = theme.ExplicitColorMap();
            if (layoutPart is not null && layoutIds.TryGetValue(layoutPart.Uri, out var layoutCreationId)) slide.LayoutId = layoutCreationId;
            result.Slides.Add(slide);
        }

        result.Images.AddRange(images.Assets);
        return result;
    }

    internal static PartContext Readers(OpenXmlPart part, ThemeInfo theme, ImageCatalog images, TableStyles tableStyles, HashSet<string> used)
    {
        DrawingReader? drawing = null;
        drawing = new DrawingReader(theme, rid => images.Add(part, rid) is { } id ? new M.PictureFill { ImageId = id } : null)
        {
            ThemePictureFill = theme.Part is { } themePart ? rid => images.Add(themePart, rid) is { } id ? new M.PictureFill { ImageId = id } : null : null,
        };
        var text = new TextReader(drawing, rid => Hyperlink(part, rid));
        var charts = new ChartReader(chartPart => new DrawingReader(theme, rid => images.Add(chartPart, rid) is { } id ? new M.PictureFill { ImageId = id } : null));
        return new PartContext
        {
            Part = part,
            Key = part.Uri.ToString(),
            Drawing = drawing,
            Text = text,
            Images = images,
            Charts = charts,
            TableStyles = tableStyles,
            UsedIds = used,
        };
    }

    private static string? Hyperlink(OpenXmlPart part, string rid) =>
        part.HyperlinkRelationships.FirstOrDefault(h => h.Id == rid)?.Uri.ToString()
        ?? part.ExternalRelationships.FirstOrDefault(h => h.Id == rid)?.Uri.ToString();

    private static M.Master Master(SlideMasterPart part, PartContext ctx)
    {
        var sldMaster = part.SlideMaster;
        var master = new M.Master
        {
            Source = part.Uri.ToString(),
            CreationId = StableIds.From($"{part.Uri}#master"),
        };
        if (ctx.Drawing.Theme.ModelColorMap() is { } map) master.ColorMap = map;
        if (sldMaster?.CommonSlideData is { } data)
        {
            if (Background(data.Background, ctx) is { } bg) master.Background = bg;
            if (data.ShapeTree is { } tree) master.Elements.AddRange(ElementReader.Tree(tree, ctx));
        }
        if (sldMaster?.TextStyles is { } styles)
        {
            var textStyles = new M.MasterTextStyles();
            if (styles.TitleStyle?.GetFirstChild<A.Level1ParagraphProperties>() is { } title) textStyles.Title = ctx.Text.Level(title);
            if (styles.BodyStyle is { } body) textStyles.Body.AddRange(ctx.Text.Levels(body));
            if (styles.OtherStyle?.GetFirstChild<A.Level1ParagraphProperties>() is { } other) textStyles.Other = ctx.Text.Level(other);
            master.TextStyles = textStyles;
        }
        return master;
    }

    private static M.Layout Layout(SlideLayoutPart part, PartContext ctx, string masterId)
    {
        var sldLayout = part.SlideLayout;
        var layout = new M.Layout
        {
            Source = part.Uri.ToString(),
            CreationId = StableIds.From($"{part.Uri}#layout"),
            MasterId = masterId,
            Type = sldLayout?.Type?.InnerText ?? "cust",
            Name = sldLayout?.CommonSlideData?.Name?.Value ?? "",
            HideMasterShapes = sldLayout?.ShowMasterShapes?.Value == false,
        };
        if (sldLayout?.CommonSlideData is { } data)
        {
            if (Background(data.Background, ctx) is { } bg) layout.Background = bg;
            if (data.ShapeTree is { } tree) layout.Elements.AddRange(ElementReader.Tree(tree, ctx));
        }
        return layout;
    }

    private static M.Slide Slide(SlidePart part, PartContext ctx, uint sldId)
    {
        var sld = part.Slide;
        var slide = new M.Slide
        {
            Source = part.Uri.ToString(),
            CreationId = SlideCreationId(sld, part, sldId, ctx.UsedIds),
            Hidden = sld?.Show?.Value == false,
            HideMasterShapes = sld?.ShowMasterShapes?.Value == false,
        };
        if (sld?.CommonSlideData is { } data)
        {
            if (Background(data.Background, ctx) is { } bg) slide.Background = bg;
            if (data.ShapeTree is { } tree) slide.Elements.AddRange(ElementReader.Tree(tree, ctx));
        }
        if (part.NotesSlidePart?.NotesSlide is { } notes && Notes(notes, ctx) is { } notesBody)
        {
            slide.Notes = notesBody;
        }
        slide.Comments.AddRange(Comments(part, ctx));
        return slide;
    }

    /// <summary>
    /// A slide's creation id: from the slide id (stable when slides move), unless that id was
    /// already used by another slide.
    /// </summary>
    private static string SlideCreationId(P.Slide? slide, SlidePart part, uint sldId, HashSet<string> used)
    {
        var id = StableIds.From($"slide#{sldId.ToString(CultureInfo.InvariantCulture)}");
        return used.Add(id) ? id : StableIds.From($"{part.Uri}#slide");
    }

    private static M.Background? Background(P.Background? background, PartContext ctx)
    {
        if (background is null) return null;
        if (background.BackgroundProperties is { } props && ctx.Drawing.FillIn(props) is { } fill)
        {
            return new M.Background { Fill = fill };
        }
        if (background.BackgroundStyleReference is { } reference)
        {
            var asFill = new A.FillReference { Index = reference.Index?.Value ?? 0 };
            foreach (var child in reference.ChildElements) asFill.AppendChild(child.CloneNode(true));
            if (ctx.Drawing.StyleFill(asFill) is { } styled) return new M.Background { Fill = styled };
        }
        return null;
    }

    /// <summary>The text of the notes page's body placeholder.</summary>
    private static M.TextBody? Notes(P.NotesSlide notes, PartContext ctx)
    {
        var body = notes.CommonSlideData?.ShapeTree?.Elements<P.Shape>()
            .FirstOrDefault(s => s.NonVisualShapeProperties?.ApplicationNonVisualDrawingProperties?.PlaceholderShape?.Type?.InnerText == "body");
        if (body?.TextBody is not { } text) return null;
        var model = ctx.Text.Body(text);
        if (model.Paragraphs.All(p => p.Runs.All(r => r.Text.Length == 0))) return null;
        return model;
    }

    private static IEnumerable<M.Comment> Comments(SlidePart part, PartContext ctx)
    {
        var list = part.GetPartsOfType<PowerPointCommentPart>().FirstOrDefault()?.CommentList;
        if (list is null) yield break;
        foreach (var c in list.Elements<CM.Comment>())
        {
            var comment = new M.Comment
            {
                Id = Guid(c.Id?.Value),
                AuthorId = Guid(c.AuthorId?.Value),
                Created = c.Created?.Value.ToUniversalTime().ToString("yyyy-MM-ddTHH:mm:ss.fffZ", CultureInfo.InvariantCulture) ?? "",
                Resolved = c.Status?.Value == CM.CommentStatus.Resolved,
                Text = Text(c.GetFirstChild<CM.TextBodyType>()),
            };
            if (c.GetFirstChild<CM.Point2DType>() is { } pos)
            {
                comment.X = pos.X?.Value ?? 0;
                comment.Y = pos.Y?.Value ?? 0;
            }
            // A comment on an object names it by creation id.
            var target = c.Descendants().FirstOrDefault(d => d.LocalName.EndsWith("Mk", StringComparison.Ordinal) && d.GetAttributes().Any(a => a.LocalName == "creationId"));
            if (target?.GetAttributes().First(a => a.LocalName == "creationId").Value is { } creation)
            {
                comment.TargetId = creation.Trim('{', '}').ToLowerInvariant();
            }
            foreach (var r in c.GetFirstChild<CM.CommentReplyList>()?.Elements<CM.CommentReply>() ?? [])
            {
                comment.Replies.Add(new M.CommentReply
                {
                    Id = Guid(r.Id?.Value),
                    AuthorId = Guid(r.AuthorId?.Value),
                    Created = r.Created?.Value.ToUniversalTime().ToString("yyyy-MM-ddTHH:mm:ss.fffZ", CultureInfo.InvariantCulture) ?? "",
                    Text = Text(r.GetFirstChild<CM.TextBodyType>()),
                });
            }
            yield return comment;
        }
    }

    private static string Text(OpenXmlElement? body) =>
        body is null ? "" : string.Join("\n", body.Elements<A.Paragraph>().Select(p => string.Concat(p.Descendants<A.Text>().Select(t => t.Text))));

    private static string Guid(string? id) => (id ?? "").Trim('{', '}').ToLowerInvariant();
}
