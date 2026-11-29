using System.Globalization;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using A = DocumentFormat.OpenXml.Drawing;
using A16 = DocumentFormat.OpenXml.Office2016.Drawing;
using M = Artiwright.Model.V1;
using P = DocumentFormat.OpenXml.Presentation;
using Svg = DocumentFormat.OpenXml.Office2019.Drawing.SVG;

namespace Artiwright.Engine.Pptx.Read;

/// <summary>The objects of a shape tree, in order, as the reader and the updater both count them.</summary>
public static class ShapeTree
{
    public static IEnumerable<OpenXmlElement> Objects(OpenXmlElement container) =>
        container.ChildElements.Where(c => c.LocalName is not ("nvGrpSpPr" or "grpSpPr" or "extLst"));

    /// <summary>The branch of mc:AlternateContent to read: the first Choice we understand, else the Fallback.</summary>
    public static OpenXmlElement? Chosen(AlternateContent alternate)
    {
        foreach (var choice in alternate.Elements<AlternateContentChoice>())
        {
            var requires = (choice.Requires?.Value ?? "").Split(' ', StringSplitOptions.RemoveEmptyEntries);
            if (requires.All(r => Understood.Contains(r) || r.StartsWith("cx", StringComparison.Ordinal)))
            {
                return choice.ChildElements.FirstOrDefault();
            }
        }
        return alternate.GetFirstChild<AlternateContentFallback>()?.ChildElements.FirstOrDefault();
    }

    public static OpenXmlElement? Fallback(AlternateContent alternate) =>
        alternate.GetFirstChild<AlternateContentFallback>()?.ChildElements.FirstOrDefault();

    private static readonly HashSet<string> Understood = ["a14", "p14", "p15", "a15", "a16", "p16", "v"];

    /// <summary>The non-visual properties (cNvPr) of an object.</summary>
    public static P.NonVisualDrawingProperties? NonVisual(OpenXmlElement element) => element switch
    {
        P.Shape s => s.NonVisualShapeProperties?.NonVisualDrawingProperties,
        P.Picture p => p.NonVisualPictureProperties?.NonVisualDrawingProperties,
        P.GraphicFrame g => g.NonVisualGraphicFrameProperties?.NonVisualDrawingProperties,
        P.GroupShape g => g.NonVisualGroupShapeProperties?.NonVisualDrawingProperties,
        P.ConnectionShape c => c.NonVisualConnectionShapeProperties?.NonVisualDrawingProperties,
        AlternateContent a => Chosen(a) is { } chosen ? NonVisual(chosen) : null,
        _ => element.Descendants<P.NonVisualDrawingProperties>().FirstOrDefault(),
    };
}

/// <summary>Maps child-group coordinates to slide coordinates.</summary>
internal readonly record struct Space(double OffsetX, double OffsetY, double ChildX, double ChildY, double ScaleX, double ScaleY)
{
    public static readonly Space Identity = new(0, 0, 0, 0, 1, 1);

    public M.Rect Map(long x, long y, long w, long h) => new()
    {
        X = (long)Math.Round(OffsetX + (x - ChildX) * ScaleX),
        Y = (long)Math.Round(OffsetY + (y - ChildY) * ScaleY),
        Width = (long)Math.Round(w * ScaleX),
        Height = (long)Math.Round(h * ScaleY),
    };

    /// <summary>The inverse of Map: a rect in slide coordinates as this space's offset and size.</summary>
    public (long X, long Y, long W, long H) Unmap(M.Rect rect) => (
        (long)Math.Round(ChildX + (rect.X - OffsetX) / (ScaleX == 0 ? 1 : ScaleX)),
        (long)Math.Round(ChildY + (rect.Y - OffsetY) / (ScaleY == 0 ? 1 : ScaleY)),
        Math.Max(0, (long)Math.Round(rect.Width / (ScaleX == 0 ? 1 : ScaleX))),
        Math.Max(0, (long)Math.Round(rect.Height / (ScaleY == 0 ? 1 : ScaleY))));

    /// <summary>The space of a group's children, given the group's own transform.</summary>
    public Space Inside(A.TransformGroup? xfrm)
    {
        if (xfrm is null) return this;
        var off = xfrm.Offset;
        var ext = xfrm.Extents;
        var chOff = xfrm.ChildOffset;
        var chExt = xfrm.ChildExtents;
        double sx = chExt?.Cx?.Value is > 0 ? (double)(ext?.Cx?.Value ?? 0) / chExt.Cx.Value : 1;
        double sy = chExt?.Cy?.Value is > 0 ? (double)(ext?.Cy?.Value ?? 0) / chExt.Cy.Value : 1;
        var outer = Map(off?.X?.Value ?? 0, off?.Y?.Value ?? 0, 0, 0);
        return new Space(outer.X, outer.Y, chOff?.X?.Value ?? 0, chOff?.Y?.Value ?? 0, ScaleX * sx, ScaleY * sy);
    }
}

/// <summary>Everything the reader needs for one part (slide, layout, master or notes page).</summary>
internal sealed class PartContext
{
    public required OpenXmlPart Part { get; init; }
    /// <summary>Part URI, the seed for derived creation ids.</summary>
    public required string Key { get; init; }
    public required DrawingReader Drawing { get; init; }
    public required TextReader Text { get; init; }
    public required ImageCatalog Images { get; init; }
    public required ChartReader Charts { get; init; }
    public required TableStyles TableStyles { get; init; }
    /// <summary>Creation ids already used in the deck (a16:creationId values copied with a slide repeat).</summary>
    public required HashSet<string> UsedIds { get; init; }
    public Dictionary<string, string> IdsByPath { get; } = [];
    public Dictionary<uint, string> IdsByShapeId { get; } = [];
}

/// <summary>Reads a shape tree (p:spTree / p:grpSp) into model elements.</summary>
internal static class ElementReader
{
    private const string TableUri = "http://schemas.openxmlformats.org/drawingml/2006/table";
    private const string ChartUri = "http://schemas.openxmlformats.org/drawingml/2006/chart";
    private const string DiagramUri = "http://schemas.openxmlformats.org/drawingml/2006/diagram";
    private const string OleUri = "http://schemas.openxmlformats.org/presentationml/2006/ole";
    private const string SvgBlipUri = "{96DAC541-7B7A-43D3-8B79-37D633B846F1}";

    public static List<M.Element> Tree(OpenXmlElement tree, PartContext ctx)
    {
        Identify(tree, "", ctx);
        return Children(tree, ctx, Space.Identity, "", null);
    }

    /// <summary>Assigns creation ids before reading, so connectors can name shapes that come later.</summary>
    private static void Identify(OpenXmlElement container, string prefix, PartContext ctx)
    {
        var i = 0;
        foreach (var child in ShapeTree.Objects(container))
        {
            var path = prefix + i++.ToString(CultureInfo.InvariantCulture);
            var nv = ShapeTree.NonVisual(child);
            var guid = nv?.Descendants<A16.CreationId>().FirstOrDefault()?.Id?.Value?.Trim('{', '}').ToLowerInvariant();
            var id = guid is { Length: 36 } && ctx.UsedIds.Add(guid) ? guid : Derived(ctx, path);
            ctx.IdsByPath[path] = id;
            if (nv?.Id?.Value is { } shapeId) ctx.IdsByShapeId.TryAdd(shapeId, id);
            var inner = child is AlternateContent alt ? ShapeTree.Chosen(alt) : child;
            if (inner is P.GroupShape group) Identify(group, path + "/", ctx);
        }
    }

    private static string Derived(PartContext ctx, string path)
    {
        var id = StableIds.From($"{ctx.Key}#{path}");
        ctx.UsedIds.Add(id);
        return id;
    }

    private static List<M.Element> Children(OpenXmlElement container, PartContext ctx, Space space, string prefix, M.Fill? groupFill)
    {
        var list = new List<M.Element>();
        var i = 0;
        foreach (var child in ShapeTree.Objects(container))
        {
            var path = prefix + i++.ToString(CultureInfo.InvariantCulture);
            var element = Object(child, ctx, space, path, groupFill);
            element.Source = path;
            element.CreationId = ctx.IdsByPath[path];
            list.Add(element);
        }
        return list;
    }

    private static M.Element Object(OpenXmlElement child, PartContext ctx, Space space, string path, M.Fill? groupFill)
    {
        switch (child)
        {
            case P.Shape shape:
                return Shape(shape, ctx, space, groupFill);
            case P.Picture picture:
                return Picture(picture, ctx, space);
            case P.GraphicFrame frame:
                return GraphicFrame(frame, ctx, space);
            case P.GroupShape group:
                return Group(group, ctx, space, path, groupFill);
            case P.ConnectionShape connector:
                return Connector(connector, ctx, space);
            case AlternateContent alternate:
                var chosen = ShapeTree.Chosen(alternate);
                var read = chosen is null ? Opaque(alternate, "unknown") : Object(chosen, ctx, space, path, groupFill);
                // A chart we cannot read: show the fallback (usually a picture of it) instead.
                if (read.SourceKind.Length > 0 && ShapeTree.Fallback(alternate) is { } fallback && fallback != chosen)
                {
                    var shown = Object(fallback, ctx, space, path, groupFill);
                    shown.SourceKind = read.SourceKind;
                    return shown;
                }
                return read;
            default:
                return Opaque(child, child.LocalName == "contentPart" ? "ink" : "unknown");
        }
    }

    // ---------------------------------------------------------------- common properties

    private static void NonVisual(M.Element element, P.NonVisualDrawingProperties? nv)
    {
        if (nv is null) return;
        element.Name = nv.Name?.Value ?? "";
        element.Description = nv.Description?.Value ?? "";
    }

    private static void Frame(M.Element element, OpenXmlCompositeElement? xfrm, Space space)
    {
        if (xfrm is null) return;
        var off = xfrm.GetFirstChild<A.Offset>();
        var ext = xfrm.GetFirstChild<A.Extents>();
        if (off is null && ext is null) return;
        element.Frame = space.Map(off?.X?.Value ?? 0, off?.Y?.Value ?? 0, ext?.Cx?.Value ?? 0, ext?.Cy?.Value ?? 0);
        var rot = xfrm.GetAttributes().FirstOrDefault(a => a.LocalName == "rot").Value;
        var flipH = xfrm.GetAttributes().FirstOrDefault(a => a.LocalName == "flipH").Value;
        var flipV = xfrm.GetAttributes().FirstOrDefault(a => a.LocalName == "flipV").Value;
        var rotation = int.TryParse(rot, NumberStyles.Integer, CultureInfo.InvariantCulture, out var r) ? r : 0;
        var h = flipH is "1" or "true";
        var v = flipV is "1" or "true";
        if (rotation != 0 || h || v)
        {
            element.Transform = new M.Transform { Rotation = rotation, FlipH = h, FlipV = v };
        }
    }

    private static M.PlaceholderRef? Placeholder(P.ApplicationNonVisualDrawingProperties? nvPr)
    {
        if (nvPr?.PlaceholderShape is not { } ph) return null;
        return new M.PlaceholderRef
        {
            Type = ph.Type?.InnerText switch
            {
                "title" => M.PlaceholderType.Title,
                "ctrTitle" => M.PlaceholderType.CenterTitle,
                "subTitle" => M.PlaceholderType.Subtitle,
                "body" => M.PlaceholderType.Body,
                "pic" => M.PlaceholderType.Picture,
                "chart" => M.PlaceholderType.Chart,
                "tbl" => M.PlaceholderType.Table,
                "dt" => M.PlaceholderType.Date,
                "ftr" => M.PlaceholderType.Footer,
                "sldNum" => M.PlaceholderType.SlideNumber,
                "sldImg" or "hdr" => M.PlaceholderType.Body,
                _ => M.PlaceholderType.Object,
            },
            Index = ph.Index?.Value ?? 0,
            Size = ph.Size?.InnerText switch
            {
                "half" => M.PlaceholderSize.Half,
                "quarter" => M.PlaceholderSize.Quarter,
                "full" => M.PlaceholderSize.Full,
                _ => M.PlaceholderSize.Unspecified,
            },
            Vertical = ph.Orientation?.InnerText == "vert",
        };
    }

    private static M.Element Opaque(OpenXmlElement element, string kind)
    {
        var result = new M.Element { SourceKind = kind };
        NonVisual(result, ShapeTree.NonVisual(element));
        return result;
    }

    // ---------------------------------------------------------------- shapes

    private static M.Element Shape(P.Shape sp, PartContext ctx, Space space, M.Fill? groupFill)
    {
        var element = new M.Element();
        var nv = sp.NonVisualShapeProperties;
        NonVisual(element, nv?.NonVisualDrawingProperties);
        if (Placeholder(nv?.ApplicationNonVisualDrawingProperties) is { } ph) element.Placeholder = ph;
        var spPr = sp.ShapeProperties;
        Frame(element, spPr?.Transform2D, space);

        var shape = new M.Shape { TextBox = nv?.NonVisualShapeDrawingProperties?.TextBox?.Value ?? false };
        Geometry(spPr, shape, element.Frame);
        Appearance(spPr, sp.ShapeStyle, ctx.Drawing, groupFill, out var fill, out var line, out var effects);
        // useBgFill: the shape is filled with the slide's background, whatever spPr and its style say.
        if (sp.UseBackgroundFill?.Value == true) fill = new M.Fill { Background = new M.BackgroundFill() };
        if (fill is not null) shape.Fill = fill;
        if (line is not null) shape.Line = line;
        if (effects is not null) shape.Effects = effects;
        if (sp.TextBody is { } body)
        {
            shape.Text = ctx.Text.Body(body);
            ApplyFontReference(shape.Text, sp.ShapeStyle?.FontReference, ctx.Drawing);
        }
        element.Shape = shape;
        return element;
    }

    /// <summary>Fill, line and effects: spPr first, then the theme styles p:style points at.</summary>
    private static void Appearance(OpenXmlCompositeElement? spPr, P.ShapeStyle? style, DrawingReader drawing, M.Fill? groupFill,
        out M.Fill? fill, out M.Line? line, out M.Effects? effects)
    {
        fill = drawing.FillIn(spPr, groupFill: groupFill) ?? drawing.StyleFill(style?.FillReference);
        var ln = spPr?.GetFirstChild<A.Outline>();
        line = drawing.Line(ln, null, drawing.StyleLine(style?.LineReference));
        effects = spPr?.GetFirstChild<A.EffectList>() is { } list ? drawing.Effects(list) : drawing.StyleEffects(style?.EffectReference);
    }

    /// <summary>
    /// p:style's font reference gives the text a default color and font (white text on PowerPoint's
    /// default shapes). The model keeps it in the shape's own list style, where it ranks the same.
    /// </summary>
    private static void ApplyFontReference(M.TextBody text, A.FontReference? fontRef, DrawingReader drawing)
    {
        if (fontRef is null) return;
        var color = drawing.ColorIn(fontRef);
        var font = fontRef.Index?.InnerText switch
        {
            "major" => "+mj-lt",
            "minor" => "+mn-lt",
            _ => null,
        };
        if (color is null && font is null) return;
        while (text.ListStyle.Count < 9) text.ListStyle.Add(new M.LevelStyle());
        foreach (var level in text.ListStyle)
        {
            level.Run ??= new M.RunProps();
            if (color is not null && level.Run.Color is null) level.Run.Color = color.Clone();
            if (font is not null && !level.Run.HasLatinFont) level.Run.LatinFont = font;
        }
    }

    private static void Geometry(OpenXmlCompositeElement? spPr, M.Shape shape, M.Rect? frame)
    {
        if (spPr?.GetFirstChild<A.PresetGeometry>() is { } preset)
        {
            shape.Preset = preset.Preset?.InnerText ?? "rect";
            shape.Adjust.AddRange(Adjust(preset.AdjustValueList));
        }
        else if (spPr?.GetFirstChild<A.CustomGeometry>() is { } custom)
        {
            shape.Custom = CustomGeometry(custom, frame);
        }
    }

    private static IEnumerable<M.AdjustValue> Adjust(A.AdjustValueList? list) =>
        (list?.Elements<A.ShapeGuide>() ?? []).Select(g =>
        {
            var formula = g.Formula?.Value ?? "";
            var value = formula.StartsWith("val ", StringComparison.Ordinal) ? DrawingReader.Long(formula[4..].Trim()) : 0;
            return new M.AdjustValue { Name = g.Name?.Value ?? "adj", Value = value };
        });

    private static M.CustomGeometry CustomGeometry(A.CustomGeometry custom, M.Rect? frame)
    {
        var result = new M.CustomGeometry();
        foreach (var path in custom.PathList?.Elements<A.Path>() ?? [])
        {
            double w = path.Width?.Value ?? frame?.Width ?? 0;
            double h = path.Height?.Value ?? frame?.Height ?? 0;
            var guides = new Guides(w, h);
            foreach (var gd in custom.AdjustValueList?.Elements<A.ShapeGuide>() ?? []) guides.Define(gd.Name?.Value ?? "", gd.Formula?.Value ?? "");
            foreach (var gd in custom.ShapeGuideList?.Elements<A.ShapeGuide>() ?? []) guides.Define(gd.Name?.Value ?? "", gd.Formula?.Value ?? "");
            M.Point Pt(A.Point? p) => new() { X = (long)Math.Round(guides.Value(p?.X?.Value ?? "0")), Y = (long)Math.Round(guides.Value(p?.Y?.Value ?? "0")) };
            var model = new M.GeometryPath
            {
                Width = (long)w,
                Height = (long)h,
                NoFill = path.Fill?.InnerText == "none",
                NoStroke = path.Stroke?.Value == false,
            };
            foreach (var cmd in path.ChildElements)
            {
                var points = cmd.Elements<A.Point>().ToList();
                M.PathCommand? command = cmd switch
                {
                    A.MoveTo => new M.PathCommand { MoveTo = Pt(points.FirstOrDefault()) },
                    A.LineTo => new M.PathCommand { LineTo = Pt(points.FirstOrDefault()) },
                    A.CubicBezierCurveTo when points.Count == 3 => new M.PathCommand { CubicTo = new M.CubicTo { Control1 = Pt(points[0]), Control2 = Pt(points[1]), End = Pt(points[2]) } },
                    A.QuadraticBezierCurveTo when points.Count == 2 => new M.PathCommand { QuadTo = new M.QuadTo { Control = Pt(points[0]), End = Pt(points[1]) } },
                    A.ArcTo arc => new M.PathCommand
                    {
                        ArcTo = new M.ArcTo
                        {
                            WidthRadius = (long)Math.Round(guides.Value(arc.WidthRadius?.Value ?? "0")),
                            HeightRadius = (long)Math.Round(guides.Value(arc.HeightRadius?.Value ?? "0")),
                            StartAngle = (int)Math.Round(guides.Value(arc.StartAngle?.Value ?? "0")),
                            SwingAngle = (int)Math.Round(guides.Value(arc.SwingAngle?.Value ?? "0")),
                        },
                    },
                    A.CloseShapePath => new M.PathCommand { Close = new M.ClosePath() },
                    _ => null,
                };
                if (command is not null) model.Commands.Add(command);
            }
            result.Paths.Add(model);
        }
        return result;
    }

    // ---------------------------------------------------------------- pictures

    private static M.Element Picture(P.Picture pic, PartContext ctx, Space space)
    {
        var element = new M.Element();
        var nv = pic.NonVisualPictureProperties;
        NonVisual(element, nv?.NonVisualDrawingProperties);
        var nvPr = nv?.ApplicationNonVisualDrawingProperties;
        if (Placeholder(nvPr) is { } ph) element.Placeholder = ph;
        if (nvPr?.GetFirstChild<A.VideoFromFile>() is not null || nvPr?.GetFirstChild<A.AudioFromFile>() is not null
            || nvPr?.Descendants().Any(d => d.LocalName == "media") == true)
        {
            element.SourceKind = "media";
        }
        var spPr = pic.ShapeProperties;
        Frame(element, spPr?.Transform2D, space);

        var blip = pic.BlipFill?.Blip;
        var imageId = blip?.Embed?.Value is { } rid ? ctx.Images.Add(ctx.Part, rid) : null;
        if (imageId is null)
        {
            element.SourceKind = element.SourceKind.Length > 0 ? element.SourceKind : "unknown";
            return element;
        }
        var picture = new M.Picture { ImageId = imageId };
        if (blip!.GetFirstChild<A.AlphaModulationFixed>()?.Amount?.Value is { } alpha && alpha < 100_000) picture.Alpha = alpha;
        if (ctx.Drawing.Duotone(blip) is { } duotone) picture.Duotone = duotone;
        if (DrawingReader.Lum(blip) is { } lum) picture.Lum = lum;
        var svg = blip!.Descendants<Svg.SVGBlip>().FirstOrDefault();
        if (svg?.Embed?.Value is { } svgRid && ctx.Images.Add(ctx.Part, svgRid) is { } svgId)
        {
            picture.SvgImageId = svgId;
        }
        if (pic.BlipFill!.SourceRectangle is { } src)
        {
            var crop = new M.Crop { Left = src.Left?.Value ?? 0, Top = src.Top?.Value ?? 0, Right = src.Right?.Value ?? 0, Bottom = src.Bottom?.Value ?? 0 };
            if ((crop.Left | crop.Top | crop.Right | crop.Bottom) != 0) picture.Crop = crop;
        }
        if (spPr?.GetFirstChild<A.PresetGeometry>() is { } preset)
        {
            var name = preset.Preset?.InnerText ?? "rect";
            if (name != "rect") picture.Preset = name;
            picture.Adjust.AddRange(Adjust(preset.AdjustValueList));
        }
        Appearance(spPr, pic.ShapeStyle, ctx.Drawing, null, out _, out var line, out var effects);
        if (line is not null) picture.Line = line;
        if (effects is not null) picture.Effects = effects;
        element.Picture = picture;
        return element;
    }

    // ---------------------------------------------------------------- graphic frames: tables, charts, SmartArt, OLE

    private static M.Element GraphicFrame(P.GraphicFrame frame, PartContext ctx, Space space)
    {
        var element = new M.Element();
        var nv = frame.NonVisualGraphicFrameProperties;
        NonVisual(element, nv?.NonVisualDrawingProperties);
        if (Placeholder(nv?.ApplicationNonVisualDrawingProperties) is { } ph) element.Placeholder = ph;
        Frame(element, frame.Transform, space);
        var data = frame.Graphic?.GraphicData;
        switch (data?.Uri?.Value)
        {
            case TableUri when data.GetFirstChild<A.Table>() is { } table:
                element.Table = TableReader.Read(table, ctx);
                break;
            case ChartUri:
                var rid = data.Descendants().FirstOrDefault(d => d.LocalName == "chart")?.GetAttributes().FirstOrDefault(a => a.LocalName == "id").Value;
                if (rid is not null && ctx.Charts.Read(ctx.Part, rid) is { } chart)
                {
                    element.Chart = chart;
                }
                else
                {
                    element.SourceKind = "chart";
                }
                break;
            case DiagramUri:
                element.SourceKind = "smartart";
                if (SmartArt(data, ctx, element.Frame, element) is { } drawn) element.Group = drawn;
                break;
            case OleUri:
                element.SourceKind = "ole";
                // The OLE object's preview picture, when it has one.
                if (data.Descendants<P.Picture>().FirstOrDefault() is { } preview && Picture(preview, ctx, Space.Identity).Picture is { } picture)
                {
                    element.Picture = picture;
                }
                else if (LegacyPreview(data, ctx) is { } legacy)
                {
                    element.Picture = legacy;
                }
                break;
            default:
                // Office 2016 charts (cx:chart) and anything newer.
                element.SourceKind = data?.Uri?.Value?.Contains("chartex", StringComparison.Ordinal) == true ? "chart" : "unknown";
                break;
        }
        return element;
    }

    /// <summary>
    /// SmartArt's content nodes (dgm:pt without a type, or "node"/"asst") with their text, and the
    /// presentation points that show them (prSet presAssocID), which the drawn shapes refer to.
    /// </summary>
    internal static (List<M.SmartArtNode> Nodes, Dictionary<string, string> PresToNode) SmartArtNodes(OpenXmlElement? root)
    {
        var nodes = new List<M.SmartArtNode>();
        var presToNode = new Dictionary<string, string>(StringComparer.Ordinal);
        if (root is null) return (nodes, presToNode);
        foreach (var pt in root.Descendants().Where(d => d.LocalName == "pt"))
        {
            var id = pt.GetAttributes().FirstOrDefault(a => a.LocalName == "modelId").Value;
            var type = pt.GetAttributes().FirstOrDefault(a => a.LocalName == "type").Value ?? "node";
            if (id is null) continue;
            if (type is "node" or "asst")
            {
                var body = pt.ChildElements.FirstOrDefault(c => c.LocalName == "t");
                var text = body is null ? "" : string.Join("\n", body.Elements<A.Paragraph>().Select(p => string.Concat(p.Descendants<A.Text>().Select(t => t.Text))));
                nodes.Add(new M.SmartArtNode { ModelId = id, Text = text });
            }
            else if (type == "pres")
            {
                var assoc = pt.ChildElements.FirstOrDefault(c => c.LocalName == "prSet")?.GetAttributes().FirstOrDefault(a => a.LocalName == "presAssocID").Value;
                if (assoc is not null) presToNode[id] = assoc;
            }
        }
        return (nodes, presToNode);
    }

    /// <summary>
    /// An older file's OLE preview: the slide's legacy VML drawing has a shape with the object's
    /// spid whose v:imagedata names the picture (often an EMF or WMF).
    /// </summary>
    private static M.Picture? LegacyPreview(A.GraphicData data, PartContext ctx)
    {
        var spid = data.Descendants().FirstOrDefault(d => d.LocalName == "oleObj")?.GetAttributes().FirstOrDefault(a => a.LocalName == "spid").Value;
        if (spid is null || ctx.Part is not SlidePart slide) return null;
        foreach (var vml in slide.VmlDrawingParts)
        {
            System.Xml.Linq.XDocument doc;
            try
            {
                using var stream = vml.GetStream();
                using var reader = new StreamReader(stream);
                doc = System.Xml.Linq.XDocument.Parse(reader.ReadToEnd());
            }
            catch (System.Xml.XmlException)
            {
                continue;
            }
            var shape = doc.Descendants().FirstOrDefault(e => e.Name.LocalName == "shape" && (string?)e.Attribute("id") == spid);
            var imageData = shape?.Descendants().FirstOrDefault(e => e.Name.LocalName == "imagedata");
            var rid = imageData?.Attributes().FirstOrDefault(a => a.Name.LocalName is "relid" or "id" && a.Name.NamespaceName.Length > 0)?.Value;
            if (rid is not null && ctx.Images.Add(vml, rid) is { } id) return new M.Picture { ImageId = id };
        }
        return null;
    }

    /// <summary>SmartArt as drawn: the shapes of its diagram drawing part, as a group to render.</summary>
    private static M.Group? SmartArt(A.GraphicData data, PartContext ctx, M.Rect? frame, M.Element element)
    {
        var dataRid = data.Descendants().FirstOrDefault(d => d.LocalName == "relIds")?.GetAttributes().FirstOrDefault(a => a.LocalName == "dm").Value;
        if (dataRid is null || frame is null) return null;
        OpenXmlPart? dataPart;
        try { dataPart = ctx.Part.GetPartById(dataRid); }
        catch (ArgumentOutOfRangeException) { return null; }
        // The text of each content node, editable; the drawn shapes say which node they show.
        var (nodes, presToNode) = SmartArtNodes(dataPart?.RootElement);
        element.SmartArt.AddRange(nodes);
        // The drawing part is named by the data part's dsp:dataModelExt relId, a relationship of the slide.
        var drawingRid = dataPart?.RootElement?.Descendants().FirstOrDefault(d => d.LocalName == "dataModelExt")?.GetAttributes().FirstOrDefault(a => a.LocalName == "relId").Value;
        if (drawingRid is null) return null;
        OpenXmlPart? drawingPart;
        try { drawingPart = ctx.Part.GetPartById(drawingRid); }
        catch (ArgumentOutOfRangeException) { return null; }
        var tree = drawingPart?.RootElement?.ChildElements.FirstOrDefault(c => c.LocalName == "spTree");
        if (tree is null) return null;
        var group = new M.Group();
        var space = new Space(frame.X, frame.Y, 0, 0, 1, 1);
        // The drawing part's own readers: its pictures and links are its relationships, not the slide's.
        var drawingCtx = PptxReader.Readers(drawingPart!, ctx.Drawing.Theme, ctx.Images, ctx.TableStyles, ctx.UsedIds);
        var i = 0;
        foreach (var sp in tree.ChildElements.Where(c => c.LocalName == "sp"))
        {
            // dsp:sp has the same content model as p:sp in another namespace: read it as one.
            var shape = new P.Shape();
            foreach (var part in sp.ChildElements)
            {
                OpenXmlCompositeElement? copy = part.LocalName switch
                {
                    "spPr" => new P.ShapeProperties(),
                    "style" => new P.ShapeStyle(),
                    "txBody" => new P.TextBody(),
                    _ => null,
                };
                if (copy is null) continue;
                foreach (var attribute in part.GetAttributes()) copy.SetAttribute(attribute);
                foreach (var grandchild in part.ChildElements) copy.AppendChild(grandchild.CloneNode(true));
                shape.AppendChild(copy);
            }
            var child = Shape(shape, drawingCtx, space, null);
            var presId = sp.GetAttributes().FirstOrDefault(a => a.LocalName == "modelId").Value;
            if (presId is not null && presToNode.TryGetValue(presId, out var nodeId)) child.Source = $"dsp:{nodeId}";
            // dsp:txXfrm places the text when it differs from the shape (e.g. text beside a circle).
            child.CreationId = StableIds.From($"{ctx.Key}#smartart#{frame.X},{frame.Y}#{i++}");
            group.Children.Add(child);
        }
        return group.Children.Count > 0 ? group : null;
    }

    // ---------------------------------------------------------------- groups and connectors

    private static M.Element Group(P.GroupShape grp, PartContext ctx, Space space, string path, M.Fill? groupFill)
    {
        var element = new M.Element();
        NonVisual(element, grp.NonVisualGroupShapeProperties?.NonVisualDrawingProperties);
        var props = grp.GroupShapeProperties;
        var xfrm = props?.TransformGroup;
        Frame(element, xfrm, space);
        var fill = ctx.Drawing.FillIn(props, groupFill: groupFill) ?? groupFill;
        element.Group = new M.Group();
        element.Group.Children.AddRange(Children(grp, ctx, space.Inside(xfrm), path + "/", fill));
        return element;
    }

    private static M.Element Connector(P.ConnectionShape cxn, PartContext ctx, Space space)
    {
        var element = new M.Element();
        var nv = cxn.NonVisualConnectionShapeProperties;
        NonVisual(element, nv?.NonVisualDrawingProperties);
        var spPr = cxn.ShapeProperties;
        Frame(element, spPr?.Transform2D, space);
        var connector = new M.Connector
        {
            Preset = spPr?.GetFirstChild<A.PresetGeometry>()?.Preset?.InnerText ?? "straightConnector1",
        };
        Appearance(spPr, cxn.ShapeStyle, ctx.Drawing, null, out _, out var line, out _);
        if (line is not null) connector.Line = line;
        var drawing = nv?.NonVisualConnectorShapeDrawingProperties;
        if (drawing?.StartConnection is { Id.Value: var startId } start && ctx.IdsByShapeId.TryGetValue(startId, out var startCreation))
        {
            connector.Start = new M.ConnectionEnd { ElementId = startCreation, Site = start.Index?.Value ?? 0 };
        }
        if (drawing?.EndConnection is { Id.Value: var endId } end && ctx.IdsByShapeId.TryGetValue(endId, out var endCreation))
        {
            connector.End = new M.ConnectionEnd { ElementId = endCreation, Site = end.Index?.Value ?? 0 };
        }
        element.Connector = connector;
        return element;
    }
}
