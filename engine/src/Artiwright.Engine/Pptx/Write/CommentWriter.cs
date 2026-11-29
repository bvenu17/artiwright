using System.Globalization;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using A = DocumentFormat.OpenXml.Drawing;
using A16 = DocumentFormat.OpenXml.Office2016.Drawing;
using AC = DocumentFormat.OpenXml.Office2016.Drawing.Command;
using CM = DocumentFormat.OpenXml.Office2021.PowerPoint.Comment;
using M = Artiwright.Model.V1;
using P = DocumentFormat.OpenXml.Presentation;
using PC = DocumentFormat.OpenXml.Office2016.Presentation.Command;

namespace Artiwright.Engine.Pptx.Write;

/// <summary>
/// Modern (threaded) comments as PowerPoint 365 writes them: ppt/authors.xml (p188:authorLst), one
/// comment part per slide (p188:cmLst) and a p188:commentRel extension on the slide. A comment on an
/// object names it by shape id and creation id, so it stays attached when the object moves.
/// </summary>
internal static class CommentWriter
{
    private const string P188 = "http://schemas.microsoft.com/office/powerpoint/2018/8/main";
    private const string SlideExtensionUri = "{6950BFC3-D8DA-4A85-94F7-54DA5524770B}";

    public static void WriteAuthors(PresentationPart presentation, IEnumerable<M.CommentAuthor> authors)
    {
        var list = new CM.AuthorList();
        list.AddNamespaceDeclaration("p188", P188);
        foreach (var a in authors)
        {
            list.AppendChild(new CM.Author
            {
                Id = Guid(a.Id),
                Name = a.Name,
                Initials = a.Initials.Length > 0 ? a.Initials : Initials(a.Name),
                UserId = a.UserId.Length > 0 ? a.UserId : a.Name,
                ProviderId = a.ProviderId.Length > 0 ? a.ProviderId : "None",
            });
        }
        presentation.AddNewPart<PowerPointAuthorsPart>().AuthorList = list;
    }

    public static void WriteComments(SlidePart slidePart, M.Slide slide, uint slideId, IReadOnlySet<string> authors)
    {
        if (slide.Comments.Count == 0)
        {
            return;
        }
        var targets = Targets(slidePart.Slide!);
        var slideValue = CreationIds.SlideValue(slide.CreationId);
        var list = new CM.CommentList();
        list.AddNamespaceDeclaration("a", "http://schemas.openxmlformats.org/drawingml/2006/main");
        list.AddNamespaceDeclaration("r", "http://schemas.openxmlformats.org/officeDocument/2006/relationships");
        list.AddNamespaceDeclaration("p188", P188);
        foreach (var c in slide.Comments)
        {
            Author(c.AuthorId, authors);
            var comment = new CM.Comment { Id = Guid(c.Id), AuthorId = Guid(c.AuthorId), Created = Created(c.Created) };
            if (c.Resolved)
            {
                comment.Status = CM.CommentStatus.Resolved;
            }
            var slideMoniker = new PC.SlideMoniker { CId = slideValue, SldId = slideId };
            if (c.TargetId.Length > 0)
            {
                if (!targets.TryGetValue(c.TargetId.ToLowerInvariant(), out var target))
                {
                    throw new ArgumentException($"A comment is on '{c.TargetId}', which is not on its slide.");
                }
                comment.AppendChild(new AC.DeMkLstDrawingElementMonikerList(new PC.DocumentMoniker(), slideMoniker, target));
            }
            else
            {
                comment.AppendChild(new PC.SlideMonikerList(new PC.DocumentMoniker(), slideMoniker));
                comment.AppendChild(new CM.Point2DType { X = c.HasX ? c.X : 0, Y = c.HasY ? c.Y : 0 });
            }
            if (c.Replies.Count > 0)
            {
                var replies = new CM.CommentReplyList();
                foreach (var r in c.Replies)
                {
                    Author(r.AuthorId, authors);
                    replies.AppendChild(new CM.CommentReply(Body(r.Text)) { Id = Guid(r.Id), AuthorId = Guid(r.AuthorId), Created = Created(r.Created) });
                }
                comment.AppendChild(replies);
            }
            comment.AppendChild(Body(c.Text));
            list.AppendChild(comment);
        }

        var part = slidePart.AddNewPart<PowerPointCommentPart>();
        part.CommentList = list;
        var rel = new CM.CommentRelationship { Id = slidePart.GetIdOfPart(part) };
        rel.AddNamespaceDeclaration("p188", P188);
        slidePart.Slide!.AppendChild(new P.SlideExtensionList(new P.SlideExtension(rel) { Uri = SlideExtensionUri }));
    }

    /// <summary>creation id → moniker for every object on the slide that has one.</summary>
    private static Dictionary<string, OpenXmlElement> Targets(P.Slide slide)
    {
        var map = new Dictionary<string, OpenXmlElement>();
        foreach (var id in slide.Descendants<A16.CreationId>())
        {
            var nv = id.Ancestors<P.NonVisualDrawingProperties>().FirstOrDefault();
            var owner = nv?.Parent?.Parent;
            if (nv?.Id is null || owner is null || id.Id?.Value is not { } guid)
            {
                continue;
            }
            OpenXmlElement? moniker = owner switch
            {
                P.Shape => new AC.ShapeMoniker { Id = nv.Id, CreationId = guid },
                P.Picture => new AC.PictureMoniker { Id = nv.Id, CreationId = guid },
                P.GraphicFrame => new AC.GraphicFrameMoniker { Id = nv.Id, CreationId = guid },
                P.ConnectionShape => new AC.ConnectorMoniker { Id = nv.Id, CreationId = guid },
                P.GroupShape => new AC.GroupShapeMoniker { Id = nv.Id, CreationId = guid },
                _ => null,
            };
            if (moniker is not null)
            {
                map[guid.Trim('{', '}').ToLowerInvariant()] = moniker;
            }
        }
        return map;
    }

    private static CM.TextBodyType Body(string text)
    {
        var body = new CM.TextBodyType(new A.BodyProperties(), new A.ListStyle());
        foreach (var line in (text.Length > 0 ? text : " ").Split('\n'))
        {
            var run = new A.Run(new A.RunProperties { Language = "en-US" }, new A.Text(line));
            body.AppendChild(new A.Paragraph(run));
        }
        return body;
    }

    private static void Author(string id, IReadOnlySet<string> authors)
    {
        if (!authors.Contains(id.ToLowerInvariant()))
        {
            throw new ArgumentException($"A comment names author '{id}', who is not in the presentation's authors.");
        }
    }

    private static string Guid(string id) =>
        System.Guid.TryParse(id, out var g)
            ? g.ToString("B").ToUpperInvariant()
            : throw new ArgumentException($"Comment and author ids must be GUIDs, got '{id}'.");

    private static DateTime Created(string created) =>
        DateTime.TryParse(created, CultureInfo.InvariantCulture, DateTimeStyles.AdjustToUniversal | DateTimeStyles.AssumeUniversal, out var when)
            ? DateTime.SpecifyKind(when, DateTimeKind.Utc)
            : new DateTime(2000, 1, 1, 0, 0, 0, DateTimeKind.Utc);

    private static string Initials(string name) =>
        string.Concat(name.Split(' ', StringSplitOptions.RemoveEmptyEntries).Take(2).Select(w => char.ToUpperInvariant(w[0])));
}
