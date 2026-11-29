using DocumentFormat.OpenXml.Packaging;
using Artiwright.Engine.Common;
using A = DocumentFormat.OpenXml.Drawing;
using M = Artiwright.Model.V1;
using P = DocumentFormat.OpenXml.Presentation;

namespace Artiwright.Engine.Pptx.Write;

/// <summary>Writes the element tree and background of one slide, layout or master part.</summary>
internal sealed class PartWriter(OpenXmlPart part, PictureWriter pictures)
{
    public TextBodyWriter Text { get; } = new(uri => part.AddHyperlinkRelationship(uri, isExternal: true).Id);

    private readonly Dictionary<M.Element, uint> ids = new(ReferenceEqualityComparer.Instance);
    private readonly Dictionary<string, uint> byCreationId = [];
    private uint nextId = 2;

    private void Assign(IEnumerable<M.Element> elements)
    {
        foreach (var element in elements)
        {
            var id = nextId++;
            ids[element] = id;
            if (element.CreationId.Length > 0)
            {
                byCreationId.TryAdd(element.CreationId, id);
            }
            if (element.KindCase == M.Element.KindOneofCase.Group)
            {
                Assign(element.Group.Children);
            }
        }
    }

    private DocumentFormat.OpenXml.OpenXmlElement? Element(M.Element element)
    {
        using var images = Images();
        var id = ids[element];
        DocumentFormat.OpenXml.OpenXmlElement? written = element.KindCase switch
        {
            M.Element.KindOneofCase.Shape => ShapeWriter.Write(element, id, Text),
            M.Element.KindOneofCase.Picture => pictures.Write(element, id, part),
            M.Element.KindOneofCase.Table => TableWriter.Write(element, id, Text),
            M.Element.KindOneofCase.Group => Group(element, id),
            M.Element.KindOneofCase.Chart => ChartFrameWriter.Write(element, id, part),
            M.Element.KindOneofCase.Connector => ConnectorWriter.Write(element, id, creationId => byCreationId.TryGetValue(creationId, out var target) ? target : null),
            _ => null,
        };
        CreationIds.Stamp(written, element.CreationId);
        return written;
    }

    private P.GroupShape Group(M.Element element, uint id)
    {
        var frame = element.Frame ?? new M.Rect();
        var group = new P.GroupShape(
            new P.NonVisualGroupShapeProperties(
                new P.NonVisualDrawingProperties { Id = id, Name = string.IsNullOrWhiteSpace(element.Name) ? $"Group {id}" : element.Name },
                new P.NonVisualGroupShapeDrawingProperties(),
                new P.ApplicationNonVisualDrawingProperties()),
            // Child space equals the group frame, so children keep slide coordinates.
            new P.GroupShapeProperties(new A.TransformGroup(
                new A.Offset { X = frame.X, Y = frame.Y },
                new A.Extents { Cx = Math.Max(0, frame.Width), Cy = Math.Max(0, frame.Height) },
                new A.ChildOffset { X = frame.X, Y = frame.Y },
                new A.ChildExtents { Cx = Math.Max(0, frame.Width), Cy = Math.Max(0, frame.Height) })));
        foreach (var child in element.Group.Children)
        {
            if (Element(child) is { } written)
            {
                group.AppendChild(written);
            }
        }
        return group;
    }

    /// <summary>
    /// Writes elements into a part that already has objects (an imported slide): shape ids start at
    /// <paramref name="firstId"/>, and connectors can glue to existing objects by creation id.
    /// </summary>
    public List<DocumentFormat.OpenXml.OpenXmlElement> Elements(IReadOnlyList<M.Element> elements, uint firstId, IReadOnlyDictionary<string, uint> existing)
    {
        ids.Clear();
        byCreationId.Clear();
        foreach (var (creationId, id) in existing) byCreationId[creationId] = id;
        nextId = firstId;
        Assign(elements);
        return [.. elements.Select(Element).OfType<DocumentFormat.OpenXml.OpenXmlElement>()];
    }

    /// <summary>The shape id given to an element by the last Elements() call.</summary>
    public uint IdOf(M.Element element) => ids[element];

    public P.CommonSlideData CommonSlideData(IEnumerable<M.Element> elements, M.Background? background, string? name = null)
    {
        var data = new P.CommonSlideData();
        if (!string.IsNullOrEmpty(name))
        {
            data.Name = name;
        }
        if (PartBackground(background) is { } bg)
        {
            data.AppendChild(bg);
        }
        data.AppendChild(Tree(elements));
        return data;
    }

    public static P.Background? Background(M.Background? background) =>
        DrawingMapper.Fill(background?.Fill) is { } fill ? new P.Background(new P.BackgroundProperties(fill, new A.EffectList())) : null;

    /// <summary>A background, resolving picture fills against this part.</summary>
    public P.Background? PartBackground(M.Background? background)
    {
        using var images = Images();
        return Background(background);
    }

    /// <summary>Lets picture fills written while the scope lasts refer to this part's images.</summary>
    public IDisposable Images()
    {
        var previous = DrawingMapper.ImageRelationship;
        DrawingMapper.ImageRelationship = assetId => pictures.Relationship(assetId, part);
        return new Restore(() => DrawingMapper.ImageRelationship = previous);
    }

    private sealed class Restore(Action restore) : IDisposable
    {
        public void Dispose() => restore();
    }

    private P.ShapeTree Tree(IEnumerable<M.Element> elements)
    {
        var tree = new P.ShapeTree(
            new P.NonVisualGroupShapeProperties(
                new P.NonVisualDrawingProperties { Id = 1U, Name = string.Empty },
                new P.NonVisualGroupShapeDrawingProperties(),
                new P.ApplicationNonVisualDrawingProperties()),
            new P.GroupShapeProperties(new A.TransformGroup(
                new A.Offset { X = 0, Y = 0 },
                new A.Extents { Cx = 0, Cy = 0 },
                new A.ChildOffset { X = 0, Y = 0 },
                new A.ChildExtents { Cx = 0, Cy = 0 })));

        // Shape ids are unique per part; 1 is the root group. Assign them all first so connectors
        // can glue to shapes that come later in the tree.
        var list = elements.ToList();
        ids.Clear();
        byCreationId.Clear();
        nextId = 2;
        Assign(list);
        foreach (var element in list)
        {
            if (Element(element) is { } written)
            {
                tree.AppendChild(written);
            }
        }
        return tree;
    }
}
