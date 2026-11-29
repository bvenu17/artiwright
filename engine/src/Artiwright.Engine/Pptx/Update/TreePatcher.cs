using System.Globalization;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using Artiwright.Engine.Common;
using Artiwright.Engine.Pptx.Read;
using Artiwright.Engine.Pptx.Write;
using A = DocumentFormat.OpenXml.Drawing;
using M = Artiwright.Model.V1;
using P = DocumentFormat.OpenXml.Presentation;
using Svg = DocumentFormat.OpenXml.Office2019.Drawing.SVG;

namespace Artiwright.Engine.Pptx.Update;

/// <summary>
/// Rebuilds the objects of one shape tree (a slide, layout or master) from the edited model. An
/// object that did not change stays exactly as it was; a changed one is patched facet by facet
/// (frame, geometry, fill, line, effects, text, picture, table cells), keeping whatever the
/// model does not cover; new objects are written by the normal writers.
/// </summary>
internal sealed class TreePatcher
{
    private readonly OpenXmlPart part;
    private readonly PartWriter writer;
    private readonly PictureWriter pictures;
    private uint nextId;
    /// <summary>Model creation id → shape id in the part, for connectors.</summary>
    private readonly Dictionary<string, uint> shapeIds = [];
    private readonly List<(P.ConnectionShape Xml, M.Connector Model)> connectors = [];

    public TreePatcher(OpenXmlPart part, PictureWriter pictures, OpenXmlElement tree)
    {
        this.part = part;
        this.pictures = pictures;
        writer = new PartWriter(part, pictures);
        var ids = tree.Descendants<P.NonVisualDrawingProperties>().Select(nv => nv.Id?.Value ?? 0).DefaultIfEmpty(1u);
        nextId = ids.Max() + 1;
    }

    public PartWriter Writer => writer;

    /// <summary>Rebuilds a slide's (or layout's, master's) shape tree.</summary>
    public void Patch(P.ShapeTree tree, IList<M.Element> original, IList<M.Element> model)
    {
        Container(tree, original, model, Space.Identity);
        // Connector ends name shapes by id, known only now that every object has one.
        foreach (var (xml, connector) in connectors)
        {
            var drawing = xml.NonVisualConnectionShapeProperties?.NonVisualConnectorShapeDrawingProperties;
            if (drawing is null) continue;
            drawing.StartConnection = End<A.StartConnection>(connector.Start);
            drawing.EndConnection = End<A.EndConnection>(connector.End);
        }
    }

    private T? End<T>(M.ConnectionEnd? end) where T : A.ConnectionType, new() =>
        end is { ElementId.Length: > 0 } && shapeIds.TryGetValue(end.ElementId, out var id) ? new T { Id = id, Index = end.Site } : null;

    private void Container(OpenXmlElement container, IList<M.Element> original, IList<M.Element> model, Space space)
    {
        var objects = ShapeTree.Objects(container).ToList();
        var byPath = new Dictionary<string, (OpenXmlElement Xml, M.Element Original)>();
        for (var i = 0; i < Math.Min(objects.Count, original.Count); i++)
        {
            byPath[original[i].Source] = (objects[i], original[i]);
        }

        // Kept objects keep their shape ids; new ones get ids after the highest in the part.
        var used = new HashSet<string>();
        var plan = new List<(M.Element Model, (OpenXmlElement Xml, M.Element Original)? Source)>();
        foreach (var e in model)
        {
            if (e.Source.Length > 0 && byPath.TryGetValue(e.Source, out var source) && used.Add(e.Source))
            {
                plan.Add((e, source));
                if (ShapeTree.NonVisual(source.Xml)?.Id?.Value is { } id) Remember(e, id);
            }
            else
            {
                plan.Add((e, null));
            }
        }
        var fresh = plan.Where(p => p.Source is null).Select(p => p.Model).ToList();
        var written = new Queue<OpenXmlElement>();
        if (fresh.Count > 0)
        {
            foreach (var x in writer.Elements(fresh, nextId, shapeIds)) written.Enqueue(x);
            foreach (var e in fresh) RememberTree(e, writer.IdOf);
            nextId = fresh.SelectMany(Flatten).Select(writer.IdOf).DefaultIfEmpty(nextId).Max() + 1;
        }

        var result = new List<OpenXmlElement>();
        foreach (var (model1, source) in plan)
        {
            if (source is { } s)
            {
                result.Add(Element(s.Xml, s.Original, model1, space));
            }
            else if (written.Count > 0)
            {
                var x = written.Dequeue();
                // Written in slide coordinates; inside a group, move it into the group's space.
                if (space != Space.Identity) Frame(x, model1, space);
                result.Add(x);
            }
        }

        foreach (var o in objects) o.Remove();
        var anchor = container.ChildElements.LastOrDefault(c => c.LocalName is "nvGrpSpPr" or "grpSpPr");
        foreach (var x in result)
        {
            if (anchor is null) container.PrependChild(x);
            else anchor.InsertAfterSelf(x);
            anchor = x;
        }
    }

    private static IEnumerable<M.Element> Flatten(M.Element e) =>
        e.KindCase == M.Element.KindOneofCase.Group ? new[] { e }.Concat(e.Group.Children.SelectMany(Flatten)) : [e];

    private void Remember(M.Element e, uint id)
    {
        if (e.CreationId.Length > 0) shapeIds.TryAdd(e.CreationId, id);
    }

    private void RememberTree(M.Element e, Func<M.Element, uint> idOf)
    {
        foreach (var x in Flatten(e)) Remember(x, idOf(x));
    }

    // ---------------------------------------------------------------- one object

    private OpenXmlElement Element(OpenXmlElement xml, M.Element original, M.Element model, Space space)
    {
        if (model.Equals(original)) return xml;

        // Objects the model can only show: their position and name, nothing else.
        if (original.SourceKind.Length > 0)
        {
            Common(xml, original, model, space);
            // SmartArt's text can change; the rest of it is kept.
            if (original.SourceKind == "smartart" && !model.SmartArt.Equals(original.SmartArt)) SmartArtPatcher.Patch(part, xml, original, model);
            return xml;
        }
        if (xml is AlternateContent alternate)
        {
            return Alternate(alternate, original, model, space);
        }
        switch (xml)
        {
            case P.Shape sp when model.KindCase == M.Element.KindOneofCase.Shape:
                Common(xml, original, model, space);
                Shape(sp, original.Shape, model.Shape);
                return xml;
            case P.Picture pic when model.KindCase == M.Element.KindOneofCase.Picture:
                Common(xml, original, model, space);
                Picture(pic, original.Picture, model.Picture);
                return xml;
            case P.GraphicFrame frame when model.KindCase == M.Element.KindOneofCase.Table && original.KindCase == M.Element.KindOneofCase.Table:
                Common(xml, original, model, space);
                Table(frame, original.Table, model.Table);
                return xml;
            case P.GraphicFrame frame when model.KindCase == M.Element.KindOneofCase.Chart && original.Chart is not null:
                if (model.Chart.Equals(original.Chart))
                {
                    Common(xml, original, model, space);
                    return xml;
                }
                return Rewrite(xml, model, space);
            case P.GroupShape group when model.KindCase == M.Element.KindOneofCase.Group:
                Common(xml, original, model, space);
                var inside = space.Inside(group.GroupShapeProperties?.TransformGroup);
                Container(group, original.Group.Children, model.Group.Children, inside);
                return xml;
            case P.ConnectionShape cxn when model.KindCase == M.Element.KindOneofCase.Connector:
                Common(xml, original, model, space);
                Connector(cxn, original.Connector, model.Connector);
                return xml;
            default:
                // The object changed kind: write it anew in its place.
                return Rewrite(xml, model, space);
        }
    }

    /// <summary>An object written from the model, keeping its shape id.</summary>
    private OpenXmlElement Rewrite(OpenXmlElement xml, M.Element model, Space space)
    {
        var id = ShapeTree.NonVisual(xml)?.Id?.Value ?? nextId++;
        var written = writer.Elements([model], id, shapeIds)[0];
        foreach (var e in Flatten(model).Skip(1)) Remember(e, writer.IdOf(e));
        nextId = Math.Max(nextId, Flatten(model).Select(writer.IdOf).Max() + 1);
        if (space != Space.Identity) Frame(written, model, space);
        return written;
    }

    /// <summary>mc:AlternateContent (an equation shape, an Office 2016 chart): patch each branch alike.</summary>
    private OpenXmlElement Alternate(AlternateContent alternate, M.Element original, M.Element model, Space space)
    {
        var onlyPlacement = Placement(original).Equals(Placement(model));
        if (!onlyPlacement)
        {
            return Rewrite(alternate, model, space);
        }
        foreach (var branch in alternate.ChildElements)
        {
            if (branch.FirstChild is { } inner) Common(inner, original, model, space);
        }
        return alternate;
    }

    /// <summary>The element without its position, name and identity.</summary>
    private static M.Element Placement(M.Element e)
    {
        var x = e.Clone();
        x.Frame = null;
        x.Transform = null;
        x.Name = "";
        x.Description = "";
        x.CreationId = "";
        return x;
    }

    // ---------------------------------------------------------------- facets shared by every object

    private void Common(OpenXmlElement xml, M.Element original, M.Element model, Space space)
    {
        if (ShapeTree.NonVisual(xml) is { } nv)
        {
            if (model.Name != original.Name) nv.Name = model.Name;
            if (model.Description != original.Description) nv.Description = model.Description.Length > 0 ? model.Description : null;
            if (model.CreationId != original.CreationId && Guid.TryParse(model.CreationId, out _))
            {
                CreationIds.Stamp(xml, model.CreationId);
            }
        }
        if (!Equals(model.Frame, original.Frame) || !Equals(model.Transform, original.Transform))
        {
            Frame(xml, model, space);
        }
    }

    /// <summary>Sets an object's position from the model (in slide coordinates), mapped into its group's space.</summary>
    private static void Frame(OpenXmlElement xml, M.Element model, Space space)
    {
        if (xml is AlternateContent alternate)
        {
            foreach (var branch in alternate.ChildElements) if (branch.FirstChild is { } inner) Frame(inner, model, space);
            return;
        }
        OpenXmlCompositeElement? holder = xml switch
        {
            P.Shape sp => sp.ShapeProperties ??= new P.ShapeProperties(),
            P.Picture pic => pic.ShapeProperties ??= new P.ShapeProperties(),
            P.ConnectionShape cxn => cxn.ShapeProperties ??= new P.ShapeProperties(),
            P.GroupShape grp => grp.GroupShapeProperties ??= new P.GroupShapeProperties(),
            _ => null,
        };
        if (model.Frame is null)
        {
            // A placeholder without a frame inherits its layout's position.
            if (holder is not null) Children.Set(holder, null, c => c.LocalName == "xfrm", Children.ShapeProperties);
            return;
        }
        var (x, y, w, h) = space.Unmap(model.Frame);
        var t = model.Transform;
        switch (xml)
        {
            case P.GraphicFrame frame:
                frame.Transform = new P.Transform(new A.Offset { X = x, Y = y }, new A.Extents { Cx = w, Cy = h });
                return;
            case P.GroupShape group:
                var props = group.GroupShapeProperties!;
                var old = props.TransformGroup;
                var xfrm = new A.TransformGroup(
                    new A.Offset { X = x, Y = y },
                    new A.Extents { Cx = w, Cy = h },
                    old?.ChildOffset?.CloneNode(true) as A.ChildOffset ?? new A.ChildOffset { X = x, Y = y },
                    old?.ChildExtents?.CloneNode(true) as A.ChildExtents ?? new A.ChildExtents { Cx = w, Cy = h });
                Rotate(xfrm, t);
                Children.Set(props, xfrm, c => c.LocalName == "xfrm", Children.ShapeProperties);
                return;
            default:
                if (holder is null) return;
                var t2d = new A.Transform2D(new A.Offset { X = x, Y = y }, new A.Extents { Cx = w, Cy = h });
                Rotate(t2d, t);
                Children.Set(holder, t2d, c => c.LocalName == "xfrm", Children.ShapeProperties);
                return;
        }
    }

    private static void Rotate(OpenXmlCompositeElement xfrm, M.Transform? t)
    {
        if (t is null) return;
        if (t.Rotation != 0) xfrm.SetAttribute(new OpenXmlAttribute("rot", "", (((t.Rotation % 21_600_000) + 21_600_000) % 21_600_000).ToString(CultureInfo.InvariantCulture)));
        if (t.FlipH) xfrm.SetAttribute(new OpenXmlAttribute("flipH", "", "1"));
        if (t.FlipV) xfrm.SetAttribute(new OpenXmlAttribute("flipV", "", "1"));
    }

    // ---------------------------------------------------------------- shapes

    private void Shape(P.Shape sp, M.Shape original, M.Shape model)
    {
        var spPr = sp.ShapeProperties ??= new P.ShapeProperties();
        if (model.Preset != original.Preset || !model.Adjust.SequenceEqual(original.Adjust) || !Equals(model.Custom, original.Custom))
        {
            OpenXmlElement? geometry = model.Custom is { Paths.Count: > 0 } custom ? ShapeWriter.CustomGeometry(custom)
                : model.Preset.Length > 0 ? ShapeWriter.PresetGeometry(model.Preset, model.Adjust) : null;
            Children.Set(spPr, geometry, c => c is A.PresetGeometry or A.CustomGeometry, Children.ShapeProperties);
        }
        Appearance(spPr, original.Fill, model.Fill, original.Line, model.Line, original.Effects, model.Effects);
        if (!Equals(model.Fill, original.Fill))
        {
            sp.UseBackgroundFill = model.Fill?.KindCase == M.Fill.KindOneofCase.Background ? true : null;
        }
        if (model.TextBox != original.TextBox && sp.NonVisualShapeProperties?.NonVisualShapeDrawingProperties is { } cNvSpPr)
        {
            cNvSpPr.TextBox = model.TextBox ? true : null;
        }
        if (!Equals(model.Text, original.Text))
        {
            if (sp.TextBody is { } body)
            {
                TextPatcher.Patch(body, original.Text, model.Text, writer.Text, model.TextBox);
            }
            else if (model.Text is not null)
            {
                sp.AppendChild(writer.Text.Body(model.Text, model.TextBox));
            }
        }
    }

    private void Appearance(OpenXmlCompositeElement spPr, M.Fill? fill0, M.Fill? fill, M.Line? line0, M.Line? line, M.Effects? effects0, M.Effects? effects)
    {
        using var images = writer.Images();
        if (!Equals(fill0, fill))
        {
            Children.Set(spPr, DrawingMapper.Fill(fill), c => Children.Fills.Contains(c.LocalName), Children.ShapeProperties);
        }
        if (!Equals(line0, line))
        {
            Children.Set(spPr, DrawingMapper.Outline(line), c => c is A.Outline, Children.ShapeProperties);
        }
        if (!Equals(effects0, effects))
        {
            Children.Set(spPr, DrawingMapper.Effects(effects), c => c is A.EffectList or A.EffectDag, Children.ShapeProperties);
        }
    }

    // ---------------------------------------------------------------- pictures

    private void Picture(P.Picture pic, M.Picture original, M.Picture model)
    {
        var blipFill = pic.BlipFill ??= new P.BlipFill(new A.Blip(), new A.Stretch(new A.FillRectangle()));
        var blip = blipFill.Blip ??= new A.Blip();
        if (model.ImageId != original.ImageId && model.ImageId.Length > 0)
        {
            blip.Embed = pictures.Relationship(model.ImageId, part);
        }
        if (model.SvgImageId != original.SvgImageId)
        {
            var svg = blip.Descendants<Svg.SVGBlip>().FirstOrDefault();
            if (model.SvgImageId.Length == 0)
            {
                svg?.Ancestors<A.BlipExtension>().FirstOrDefault()?.Remove();
            }
            else if (svg is not null)
            {
                svg.Embed = pictures.Relationship(model.SvgImageId, part);
            }
            else
            {
                var list = blip.GetFirstChild<A.BlipExtensionList>() ?? blip.AppendChild(new A.BlipExtensionList());
                list.AppendChild(new A.BlipExtension(new Svg.SVGBlip { Embed = pictures.Relationship(model.SvgImageId, part) }) { Uri = "{96DAC541-7B7A-43D3-8B79-37D633B846F1}" });
            }
        }
        if (model.Alpha != original.Alpha || model.HasAlpha != original.HasAlpha)
        {
            foreach (var a in blip.Elements<A.AlphaModulationFixed>().ToList()) a.Remove();
            if (model.HasAlpha && model.Alpha < 100_000) blip.PrependChild(new A.AlphaModulationFixed { Amount = model.Alpha });
        }
        if (!Equals(model.Lum, original.Lum))
        {
            foreach (var l in blip.Elements<A.LuminanceEffect>().ToList()) l.Remove();
            if (DrawingMapper.Lum(model.Lum) is { } lum) blip.PrependChild(lum);
        }
        if (!Equals(model.Duotone, original.Duotone))
        {
            foreach (var d in blip.Elements<A.Duotone>().ToList()) d.Remove();
            if (model.Duotone is { Dark: { } dark, Light: { } light }) blip.PrependChild(new A.Duotone(DrawingMapper.Color(dark), DrawingMapper.Color(light)));
        }
        if (!Equals(model.Crop, original.Crop))
        {
            blipFill.SourceRectangle?.Remove();
            if (model.Crop is { } c && (c.Left | c.Top | c.Right | c.Bottom) != 0)
            {
                blip.InsertAfterSelf(new A.SourceRectangle { Left = c.Left, Top = c.Top, Right = c.Right, Bottom = c.Bottom });
            }
        }
        var spPr = pic.ShapeProperties ??= new P.ShapeProperties();
        if (model.Preset != original.Preset || !model.Adjust.SequenceEqual(original.Adjust))
        {
            Children.Set(spPr, ShapeWriter.PresetGeometry(model.Preset.Length > 0 ? model.Preset : "rect", model.Adjust),
                c => c is A.PresetGeometry or A.CustomGeometry, Children.ShapeProperties);
        }
        Appearance(spPr, null, null, original.Line, model.Line, original.Effects, model.Effects);
    }

    // ---------------------------------------------------------------- tables

    private void Table(P.GraphicFrame frame, M.Table original, M.Table model)
    {
        var data = frame.Graphic?.GraphicData;
        var tbl = data?.GetFirstChild<A.Table>();
        if (tbl is null) return;
        using var images = writer.Images();
        if (!SameGrid(original, model))
        {
            TableWriter.Validate(model);
            tbl.InsertBeforeSelf(TableWriter.TableElement(model, writer.Text));
            tbl.Remove();
            return;
        }
        if (!Equals(model.Flags, original.Flags) || model.StyleId != original.StyleId)
        {
            var fresh = TableWriter.TableElement(new M.Table { Flags = model.Flags, StyleId = model.StyleId, ColumnWidths = { 0 }, Rows = { new M.TableRow() } }, writer.Text);
            Children.Set(tbl, fresh.TableProperties!.CloneNode(true), c => c is A.TableProperties, ["tblPr", "tblGrid", "tr", "extLst"]);
        }
        var cols = tbl.TableGrid?.Elements<A.GridColumn>().ToList() ?? [];
        for (var c = 0; c < Math.Min(cols.Count, model.ColumnWidths.Count); c++)
        {
            if (model.ColumnWidths[c] != original.ColumnWidths[c]) cols[c].Width = model.ColumnWidths[c];
        }
        var rows = tbl.Elements<A.TableRow>().ToList();
        for (var r = 0; r < Math.Min(rows.Count, model.Rows.Count); r++)
        {
            var (o, m) = (original.Rows[r], model.Rows[r]);
            if (o.Equals(m)) continue;
            if (o.Height != m.Height) rows[r].Height = m.Height;
            var cells = rows[r].Elements<A.TableCell>().ToList();
            for (var c = 0; c < Math.Min(cells.Count, m.Cells.Count); c++)
            {
                var (oc, mc) = (o.Cells[c], m.Cells[c]);
                if (oc.Equals(mc)) continue;
                if (!Equals(oc.Text, mc.Text))
                {
                    var body = cells[c].TextBody ??= new A.TextBody(new A.BodyProperties(), new A.ListStyle(), new A.Paragraph());
                    TextPatcher.Patch(body, oc.Text, mc.Text, writer.Text, isTextBox: false, math: false);
                }
                var (po, pm) = (CellProps(oc), CellProps(mc));
                if (!po.Equals(pm))
                {
                    Children.Set(cells[c], TableWriter.CellProperties(mc), x => x is A.TableCellProperties, ["txBody", "tcPr", "extLst"]);
                }
            }
        }
    }

    private static bool SameGrid(M.Table a, M.Table b)
    {
        if (a.ColumnWidths.Count != b.ColumnWidths.Count || a.Rows.Count != b.Rows.Count) return false;
        for (var r = 0; r < a.Rows.Count; r++)
        {
            if (a.Rows[r].Cells.Count != b.Rows[r].Cells.Count) return false;
            for (var c = 0; c < a.Rows[r].Cells.Count; c++)
            {
                var (x, y) = (a.Rows[r].Cells[c], b.Rows[r].Cells[c]);
                if (x.GridSpan != y.GridSpan || x.RowSpan != y.RowSpan || x.HMerge != y.HMerge || x.VMerge != y.VMerge) return false;
            }
        }
        return true;
    }

    /// <summary>A cell without its text: what a:tcPr holds.</summary>
    private static M.TableCell CellProps(M.TableCell cell)
    {
        var x = cell.Clone();
        x.Text = null;
        return x;
    }

    // ---------------------------------------------------------------- connectors

    private void Connector(P.ConnectionShape cxn, M.Connector original, M.Connector model)
    {
        var spPr = cxn.ShapeProperties ??= new P.ShapeProperties();
        if (model.Preset != original.Preset)
        {
            Children.Set(spPr, ShapeWriter.PresetGeometry(model.Preset.Length > 0 ? model.Preset : "straightConnector1", []),
                c => c is A.PresetGeometry or A.CustomGeometry, Children.ShapeProperties);
        }
        if (!Equals(model.Line, original.Line))
        {
            Children.Set(spPr, DrawingMapper.Outline(model.Line), c => c is A.Outline, Children.ShapeProperties);
        }
        if (!Equals(model.Start, original.Start) || !Equals(model.End, original.End))
        {
            connectors.Add((cxn, model));
        }
    }
}
