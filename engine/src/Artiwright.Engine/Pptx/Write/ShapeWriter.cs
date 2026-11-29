using System.Globalization;
using DocumentFormat.OpenXml;
using Artiwright.Engine.Common;
using A = DocumentFormat.OpenXml.Drawing;
using M = Artiwright.Model.V1;
using P = DocumentFormat.OpenXml.Presentation;

namespace Artiwright.Engine.Pptx.Write;

/// <summary>Builds p:sp elements from model elements.</summary>
internal static class ShapeWriter
{
    /// <summary>
    /// A shape. One whose text holds an equation is written twice inside mc:AlternateContent, as
    /// PowerPoint does: with the equation for readers that know a14 (PowerPoint 2010 and later),
    /// with its plain-text form for the others.
    /// </summary>
    public static OpenXmlElement Write(M.Element element, uint shapeId, TextBodyWriter text)
    {
        if (element.Shape?.Text?.Paragraphs.Any(p => p.Math.Length > 0) != true)
        {
            return Shape(element, shapeId, text, math: false);
        }
        var choice = new AlternateContentChoice { Requires = "a14" };
        choice.AddNamespaceDeclaration("a14", "http://schemas.microsoft.com/office/drawing/2010/main");
        choice.AppendChild(Shape(element, shapeId, text, math: true));
        var content = new AlternateContent(choice, new AlternateContentFallback(Shape(element, shapeId, text, math: false)));
        content.AddNamespaceDeclaration("mc", "http://schemas.openxmlformats.org/markup-compatibility/2006");
        return content;
    }

    private static P.Shape Shape(M.Element element, uint shapeId, TextBodyWriter text, bool math)
    {
        var shape = element.Shape ?? new M.Shape();
        var preset = string.IsNullOrEmpty(shape.Preset) ? "rect" : shape.Preset;
        var name = string.IsNullOrWhiteSpace(element.Name) ? $"{DefaultName(shape, preset)} {shapeId}" : element.Name;

        var nvProps = new P.NonVisualDrawingProperties { Id = shapeId, Name = name };
        if (element.Description.Length > 0)
        {
            nvProps.Description = element.Description;
        }
        var drawingProps = new P.NonVisualShapeDrawingProperties();
        if (shape.TextBox)
        {
            drawingProps.TextBox = true;
        }
        var isPlaceholder = element.Placeholder is not null;
        if (isPlaceholder)
        {
            drawingProps.AppendChild(new A.ShapeLocks { NoGrouping = true });
        }

        var result = new P.Shape(
            new P.NonVisualShapeProperties(nvProps, drawingProps, Placeholders.AppProperties(element.Placeholder)),
            ShapeProperties(element, shape, preset));
        if (shape.Fill?.KindCase == M.Fill.KindOneofCase.Background) result.UseBackgroundFill = true;

        if (shape.Text is not null || shape.TextBox || isPlaceholder)
        {
            result.AppendChild(text.Body(shape.Text, shape.TextBox, math));
        }
        return result;
    }

    private static P.ShapeProperties ShapeProperties(M.Element element, M.Shape shape, string preset)
    {
        // Placeholders may omit the frame and geometry to inherit them from the layout.
        var inherit = element.Placeholder is not null;
        var props = new P.ShapeProperties();
        if (element.Frame is null && inherit)
        {
            AppendAppearance(props, shape);
            return props;
        }
        var frame = element.Frame ?? new M.Rect();
        var xfrm = new A.Transform2D(
            new A.Offset { X = frame.X, Y = frame.Y },
            new A.Extents { Cx = Math.Max(0, frame.Width), Cy = Math.Max(0, frame.Height) });
        if (element.Transform is { } t)
        {
            if (t.Rotation != 0)
            {
                xfrm.Rotation = ((t.Rotation % 21_600_000) + 21_600_000) % 21_600_000;
            }
            if (t.FlipH)
            {
                xfrm.HorizontalFlip = true;
            }
            if (t.FlipV)
            {
                xfrm.VerticalFlip = true;
            }
        }

        // CT_ShapeProperties child order: xfrm, geometry, fill, ln, effects.
        props.AppendChild(xfrm);
        if (shape.Custom is { Paths.Count: > 0 } custom)
        {
            props.AppendChild(CustomGeometry(custom));
        }
        else if (!(inherit && string.IsNullOrEmpty(shape.Preset)))
        {
            props.AppendChild(PresetGeometry(preset, shape.Adjust));
        }
        AppendAppearance(props, shape);
        return props;
    }

    private static void AppendAppearance(P.ShapeProperties props, M.Shape shape)
    {
        if (DrawingMapper.Fill(shape.Fill) is { } fill)
        {
            props.AppendChild(fill);
        }
        else if (shape.TextBox)
        {
            props.AppendChild(new A.NoFill());
        }
        if (DrawingMapper.Outline(shape.Line) is { } outline)
        {
            props.AppendChild(outline);
        }
        if (DrawingMapper.Effects(shape.Effects) is { } effects)
        {
            props.AppendChild(effects);
        }
    }

    public static A.PresetGeometry PresetGeometry(string preset, IEnumerable<M.AdjustValue> adjust)
    {
        var guides = new A.AdjustValueList(adjust.Select(a => new A.ShapeGuide
        {
            Name = a.Name,
            Formula = "val " + a.Value.ToString(CultureInfo.InvariantCulture),
        }));
        return new A.PresetGeometry(guides) { Preset = Enums.Check(new A.ShapeTypeValues(preset), "preset geometry") };
    }

    public static A.CustomGeometry CustomGeometry(M.CustomGeometry custom)
    {
        var paths = new A.PathList();
        foreach (var path in custom.Paths)
        {
            var p = new A.Path { Width = path.Width, Height = path.Height };
            if (path.NoFill)
            {
                p.Fill = A.PathFillModeValues.None;
            }
            if (path.NoStroke)
            {
                p.Stroke = false;
            }
            foreach (var cmd in path.Commands)
            {
                p.AppendChild<OpenXmlElement>(cmd.CommandCase switch
                {
                    M.PathCommand.CommandOneofCase.MoveTo => new A.MoveTo(Pt(cmd.MoveTo)),
                    M.PathCommand.CommandOneofCase.LineTo => new A.LineTo(Pt(cmd.LineTo)),
                    M.PathCommand.CommandOneofCase.CubicTo => new A.CubicBezierCurveTo(Pt(cmd.CubicTo.Control1), Pt(cmd.CubicTo.Control2), Pt(cmd.CubicTo.End)),
                    M.PathCommand.CommandOneofCase.QuadTo => new A.QuadraticBezierCurveTo(Pt(cmd.QuadTo.Control), Pt(cmd.QuadTo.End)),
                    M.PathCommand.CommandOneofCase.ArcTo => new A.ArcTo
                    {
                        WidthRadius = Str(cmd.ArcTo.WidthRadius),
                        HeightRadius = Str(cmd.ArcTo.HeightRadius),
                        StartAngle = Str(cmd.ArcTo.StartAngle),
                        SwingAngle = Str(cmd.ArcTo.SwingAngle),
                    },
                    M.PathCommand.CommandOneofCase.Close => new A.CloseShapePath(),
                    _ => throw new ArgumentException("Empty path command in custom geometry."),
                });
            }
            paths.AppendChild(p);
        }
        return new A.CustomGeometry(
            new A.AdjustValueList(),
            new A.ShapeGuideList(),
            new A.AdjustHandleList(),
            new A.ConnectionSiteList(),
            new A.Rectangle { Left = "l", Top = "t", Right = "r", Bottom = "b" },
            paths);
    }

    private static A.Point Pt(M.Point? p) => new() { X = Str(p?.X ?? 0), Y = Str(p?.Y ?? 0) };

    private static string Str(long value) => value.ToString(CultureInfo.InvariantCulture);

    private static string DefaultName(M.Shape shape, string preset) =>
        shape.TextBox ? "TextBox" : shape.Custom is { Paths.Count: > 0 } ? "Freeform" : preset switch
        {
            "rect" => "Rectangle",
            "roundRect" => "Rounded Rectangle",
            "ellipse" => "Oval",
            _ => char.ToUpperInvariant(preset[0]) + preset[1..],
        };
}
