using Artiwright.Engine.Common;
using A = DocumentFormat.OpenXml.Drawing;
using M = Artiwright.Model.V1;
using P = DocumentFormat.OpenXml.Presentation;

namespace Artiwright.Engine.Pptx.Write;

/// <summary>Writes p:cxnSp connectors, glued to shapes by id so PowerPoint reroutes them when shapes move.</summary>
internal static class ConnectorWriter
{
    public static P.ConnectionShape Write(M.Element element, uint shapeId, Func<string, uint?> resolve)
    {
        var connector = element.Connector;
        var drawing = new P.NonVisualConnectorShapeDrawingProperties();
        if (End(connector.Start, resolve) is { } start)
        {
            drawing.AppendChild(new A.StartConnection { Id = start.Id, Index = start.Site });
        }
        if (End(connector.End, resolve) is { } end)
        {
            drawing.AppendChild(new A.EndConnection { Id = end.Id, Index = end.Site });
        }

        var frame = element.Frame ?? new M.Rect();
        var xfrm = new A.Transform2D(
            new A.Offset { X = frame.X, Y = frame.Y },
            new A.Extents { Cx = Math.Max(0, frame.Width), Cy = Math.Max(0, frame.Height) });
        if (element.Transform is { } t)
        {
            if (t.Rotation != 0) xfrm.Rotation = ((t.Rotation % 21_600_000) + 21_600_000) % 21_600_000;
            if (t.FlipH) xfrm.HorizontalFlip = true;
            if (t.FlipV) xfrm.VerticalFlip = true;
        }

        var preset = connector.Preset.Length > 0 ? connector.Preset : "straightConnector1";
        var props = new P.ShapeProperties(xfrm, new A.PresetGeometry(new A.AdjustValueList()) { Preset = Enums.Check(new A.ShapeTypeValues(preset), "connector geometry") });
        if (DrawingMapper.Outline(connector.Line) is { } outline)
        {
            props.AppendChild(outline);
        }

        return new P.ConnectionShape(
            new P.NonVisualConnectionShapeProperties(
                new P.NonVisualDrawingProperties { Id = shapeId, Name = string.IsNullOrWhiteSpace(element.Name) ? $"Connector {shapeId}" : element.Name },
                drawing,
                new P.ApplicationNonVisualDrawingProperties()),
            props);
    }

    private static (uint Id, uint Site)? End(M.ConnectionEnd? end, Func<string, uint?> resolve) =>
        end is { ElementId.Length: > 0 } && resolve(end.ElementId) is { } id ? (id, end.Site) : null;
}
