using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using Artiwright.Engine.Charts;
using A = DocumentFormat.OpenXml.Drawing;
using C = DocumentFormat.OpenXml.Drawing.Charts;
using M = Artiwright.Model.V1;
using P = DocumentFormat.OpenXml.Presentation;

namespace Artiwright.Engine.Pptx.Write;

/// <summary>A chart on a slide: a graphic frame pointing at a chart part, which embeds its workbook.</summary>
internal static class ChartFrameWriter
{
    private const string ChartUri = "http://schemas.openxmlformats.org/drawingml/2006/chart";

    public static OpenXmlElement Write(M.Element element, uint shapeId, OpenXmlPart part)
    {
        var chart = element.Chart;
        if (ChartExWriter.Handles(chart.Type))
        {
            return WriteChartEx(element, shapeId, part);
        }
        var data = new ChartData(chart);
        var chartPart = part.AddNewPart<ChartPart>();
        // The typed overload names the part *.xlsx, like PowerPoint does, rather than *.bin.
        var workbook = chartPart.AddEmbeddedPackagePart(EmbeddedPackagePartType.Xlsx);
        using (var stream = new MemoryStream(EmbeddedWorkbook.Write(data)))
        {
            workbook.FeedData(stream);
        }
        chartPart.ChartSpace = ChartWriter.Write(chart, data, chartPart.GetIdOfPart(workbook));

        return Frame(element, shapeId, new A.GraphicData(new C.ChartReference { Id = part.GetIdOfPart(chartPart) }) { Uri = ChartUri });
    }

    private static P.GraphicFrame Frame(M.Element element, uint shapeId, A.GraphicData graphicData)
    {
        var frame = element.Frame ?? new M.Rect();
        return new P.GraphicFrame(
            new P.NonVisualGraphicFrameProperties(
                NonVisual(element, shapeId),
                new P.NonVisualGraphicFrameDrawingProperties(new A.GraphicFrameLocks { NoGrouping = true }),
                new P.ApplicationNonVisualDrawingProperties()),
            new P.Transform(new A.Offset { X = frame.X, Y = frame.Y }, new A.Extents { Cx = Math.Max(0, frame.Width), Cy = Math.Max(0, frame.Height) }),
            new A.Graphic(graphicData));
    }

    private static P.NonVisualDrawingProperties NonVisual(M.Element element, uint shapeId)
    {
        var nvProps = new P.NonVisualDrawingProperties
        {
            Id = shapeId,
            Name = string.IsNullOrWhiteSpace(element.Name) ? $"Chart {shapeId}" : element.Name,
        };
        if (element.Description.Length > 0)
        {
            nvProps.Description = element.Description;
        }
        return nvProps;
    }

    /// <summary>
    /// An Office 2016 chart: mc:AlternateContent whose Choice (for readers that understand chartex)
    /// is a graphic frame pointing at a chartex part, and whose Fallback is a picture of the chart
    /// (or, without one, a note), which LibreOffice, Google Slides and older PowerPoint show.
    /// </summary>
    private static AlternateContent WriteChartEx(M.Element element, uint shapeId, OpenXmlPart part)
    {
        var chart = element.Chart;
        var data = new ChartData(chart);
        var chartPart = part.AddNewPart<ExtendedChartPart>();
        var workbook = chartPart.AddEmbeddedPackagePart(EmbeddedPackagePartType.Xlsx);
        using (var stream = new MemoryStream(EmbeddedWorkbook.Write(data)))
        {
            workbook.FeedData(stream);
        }
        chartPart.ChartSpace = ChartExWriter.Write(chart, data, chartPart.GetIdOfPart(workbook));
        // Office's chartex parts always come with a chart style and a color style.
        ChartStyleWriter.Add(chartPart, chart.Type);

        var reference = new OpenXmlUnknownElement("cx", "chart", ChartExWriter.GraphicDataUri);
        reference.SetAttribute(new OpenXmlAttribute("r", "id", RelationshipsNs, part.GetIdOfPart(chartPart)));
        var choiceFrame = Frame(element, shapeId, new A.GraphicData(reference) { Uri = ChartExWriter.GraphicDataUri });

        var (prefix, ns) = ChartExWriter.Requirement(chart.Type);
        var choice = new AlternateContentChoice { Requires = prefix };
        choice.AddNamespaceDeclaration(prefix, ns);
        choice.AppendChild(choiceFrame);
        var content = new AlternateContent(choice, new AlternateContentFallback(Fallback(element, shapeId, part)));
        content.AddNamespaceDeclaration("mc", "http://schemas.openxmlformats.org/markup-compatibility/2006");
        return content;
    }

    private const string RelationshipsNs = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

    private static OpenXmlElement Fallback(M.Element element, uint shapeId, OpenXmlPart part)
    {
        var frame = element.Frame ?? new M.Rect();
        var transform = new A.Transform2D(
            new A.Offset { X = frame.X, Y = frame.Y },
            new A.Extents { Cx = Math.Max(0, frame.Width), Cy = Math.Max(0, frame.Height) });
        var geometry = new A.PresetGeometry(new A.AdjustValueList()) { Preset = A.ShapeTypeValues.Rectangle };
        if (element.Chart.FallbackPng.Length > 0)
        {
            ImagePart image = part switch
            {
                SlidePart s => s.AddImagePart(ImagePartType.Png),
                SlideLayoutPart l => l.AddImagePart(ImagePartType.Png),
                SlideMasterPart m => m.AddImagePart(ImagePartType.Png),
                _ => throw new ArgumentException("Charts can only be on slides, layouts and masters."),
            };
            using (var stream = new MemoryStream(element.Chart.FallbackPng.ToByteArray()))
            {
                image.FeedData(stream);
            }
            return new P.Picture(
                new P.NonVisualPictureProperties(
                    NonVisual(element, shapeId),
                    new P.NonVisualPictureDrawingProperties(new A.PictureLocks { NoGrouping = true, NoChangeAspect = true }),
                    new P.ApplicationNonVisualDrawingProperties()),
                new P.BlipFill(new A.Blip { Embed = part.GetIdOfPart(image) }, new A.Stretch(new A.FillRectangle())),
                new P.ShapeProperties(transform, geometry));
        }
        return new P.Shape(
            new P.NonVisualShapeProperties(
                NonVisual(element, shapeId),
                new P.NonVisualShapeDrawingProperties(new A.ShapeLocks { NoTextEdit = true }),
                new P.ApplicationNonVisualDrawingProperties()),
            new P.ShapeProperties(transform, geometry),
            new P.TextBody(
                new A.BodyProperties { Anchor = A.TextAnchoringTypeValues.Center },
                new A.ListStyle(),
                new A.Paragraph(
                    new A.ParagraphProperties { Alignment = A.TextAlignmentTypeValues.Center },
                    new A.Run(new A.RunProperties { Language = "en-US", FontSize = 1600 }, new A.Text("This chart needs PowerPoint 2016 or later.")))));
    }
}
