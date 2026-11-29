using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using Artiwright.Engine.Charts;
using A = DocumentFormat.OpenXml.Drawing;
using C = DocumentFormat.OpenXml.Drawing.Charts;
using M = Artiwright.Model.V1;
using Xdr = DocumentFormat.OpenXml.Drawing.Spreadsheet;

namespace Artiwright.Engine.Xlsx.Write;

/// <summary>A sheet's drawing part: charts and pictures, each anchored to two cells.</summary>
internal static class DrawingWriter
{
    private const string ChartUri = "http://schemas.openxmlformats.org/drawingml/2006/chart";

    public static void Write(DrawingsPart part, M.Worksheet sheet, IReadOnlyDictionary<string, M.ImageAsset> images)
    {
        var drawing = new Xdr.WorksheetDrawing();
        drawing.AddNamespaceDeclaration("xdr", "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing");
        drawing.AddNamespaceDeclaration("a", "http://schemas.openxmlformats.org/drawingml/2006/main");
        Add(part, drawing, sheet.Drawings, images, 2);
        part.WorksheetDrawing = drawing;
    }

    /// <summary>Adds drawings after the ones a sheet's drawing part already has (opened workbooks).</summary>
    public static void Append(DrawingsPart part, IEnumerable<M.Drawing> drawings, IReadOnlyDictionary<string, M.ImageAsset> images)
    {
        var root = part.WorksheetDrawing;
        if (root is null)
        {
            Write(part, new M.Worksheet { Drawings = { drawings } }, images);
            part.WorksheetDrawing!.Save();
            return;
        }
        var ids = root.Descendants<Xdr.NonVisualDrawingProperties>().Select(p => p.Id?.Value ?? 0).DefaultIfEmpty(1u);
        Add(part, root, drawings, images, ids.Max() + 1);
        root.Save();
    }

    private static void Add(DrawingsPart part, Xdr.WorksheetDrawing drawing, IEnumerable<M.Drawing> drawings, IReadOnlyDictionary<string, M.ImageAsset> images, uint firstId)
    {
        var imageParts = new Dictionary<string, string>();
        var id = firstId;
        foreach (var d in drawings)
        {
            if (d.From is null || d.To is null)
            {
                throw new ArgumentException($"Drawing \"{d.Name}\" needs both anchor corners.");
            }
            if (d.To.Row < d.From.Row || d.To.Column < d.From.Column)
            {
                throw new ArgumentException($"Drawing \"{d.Name}\": the bottom-right corner is above or left of the top-left one.");
            }
            var anchor = new Xdr.TwoCellAnchor(Marker<Xdr.FromMarker>(d.From), Marker<Xdr.ToMarker>(d.To)) { EditAs = Xdr.EditAsValues.OneCell };
            OpenXmlElement content = d.KindCase switch
            {
                M.Drawing.KindOneofCase.Chart => Chart(part, d, id),
                M.Drawing.KindOneofCase.Picture => Picture(part, d, id, images, imageParts),
                _ => throw new ArgumentException($"Drawing \"{d.Name}\" has no chart or picture."),
            };
            anchor.AppendChild(content);
            anchor.AppendChild(new Xdr.ClientData());
            drawing.AppendChild(anchor);
            id++;
        }
    }

    private static T Marker<T>(M.CellAnchor at) where T : Xdr.MarkerType, new()
    {
        if (at.Row >= CellRef.MaxRows || at.Column >= CellRef.MaxColumns)
        {
            throw new ArgumentException($"Anchor row {at.Row + 1}, column {at.Column + 1} is outside the worksheet.");
        }
        var marker = new T();
        marker.Append(
            new Xdr.ColumnId(at.Column.ToString(System.Globalization.CultureInfo.InvariantCulture)),
            new Xdr.ColumnOffset(Math.Max(0, at.ColumnOffset).ToString(System.Globalization.CultureInfo.InvariantCulture)),
            new Xdr.RowId(at.Row.ToString(System.Globalization.CultureInfo.InvariantCulture)),
            new Xdr.RowOffset(Math.Max(0, at.RowOffset).ToString(System.Globalization.CultureInfo.InvariantCulture)));
        return marker;
    }

    private static Xdr.NonVisualDrawingProperties NonVisual(M.Drawing d, uint id, string kind)
    {
        var props = new Xdr.NonVisualDrawingProperties { Id = id, Name = d.Name.Length > 0 ? d.Name : $"{kind} {id - 1}" };
        if (d.Description.Length > 0) props.Description = d.Description;
        return props;
    }

    private static OpenXmlElement Chart(DrawingsPart part, M.Drawing d, uint id)
    {
        var chart = d.Chart;
        if (ChartExWriter.Handles(chart.Type)) return ChartEx(part, d, id);
        var data = new ChartData(chart, d.CategoriesSource, d.SeriesSources);
        var chartPart = part.AddNewPart<ChartPart>();
        chartPart.ChartSpace = ChartWriter.Write(chart, data, null);
        return new Xdr.GraphicFrame(
            new Xdr.NonVisualGraphicFrameProperties(NonVisual(d, id, "Chart"), new Xdr.NonVisualGraphicFrameDrawingProperties()),
            new Xdr.Transform(new A.Offset { X = 0, Y = 0 }, new A.Extents { Cx = 0, Cy = 0 }),
            new A.Graphic(new A.GraphicData(new C.ChartReference { Id = part.GetIdOfPart(chartPart) }) { Uri = ChartUri }))
        { Macro = "" };
    }

    private const string RelationshipsNs = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

    /// <summary>
    /// An Office 2016 chart (waterfall, funnel, treemap, sunburst, histogram, pareto, box and whisker):
    /// mc:AlternateContent whose Choice is a graphic frame pointing at a chartex part that reads the
    /// sheet's cells, and whose Fallback is a note for versions of Excel before 2016.
    /// </summary>
    private static AlternateContent ChartEx(DrawingsPart part, M.Drawing d, uint id)
    {
        var chart = d.Chart;
        var data = new ChartData(chart, d.CategoriesSource, d.SeriesSources);
        var chartPart = part.AddNewPart<ExtendedChartPart>();
        chartPart.ChartSpace = ChartExWriter.Write(chart, data, null);
        ChartStyleWriter.Add(chartPart, chart.Type);

        var reference = new OpenXmlUnknownElement("cx", "chart", ChartExWriter.GraphicDataUri);
        reference.SetAttribute(new OpenXmlAttribute("r", "id", RelationshipsNs, part.GetIdOfPart(chartPart)));
        var frame = new Xdr.GraphicFrame(
            new Xdr.NonVisualGraphicFrameProperties(NonVisual(d, id, "Chart"), new Xdr.NonVisualGraphicFrameDrawingProperties()),
            new Xdr.Transform(new A.Offset { X = 0, Y = 0 }, new A.Extents { Cx = 0, Cy = 0 }),
            new A.Graphic(new A.GraphicData(reference) { Uri = ChartExWriter.GraphicDataUri }))
        { Macro = "" };
        var (prefix, ns) = ChartExWriter.Requirement(chart.Type);
        var choice = new AlternateContentChoice { Requires = prefix };
        choice.AddNamespaceDeclaration(prefix, ns);
        choice.AppendChild(frame);
        var note = new Xdr.Shape(
            new Xdr.NonVisualShapeProperties(NonVisual(d, id, "Chart"), new Xdr.NonVisualShapeDrawingProperties(new A.ShapeLocks { NoTextEdit = true })),
            new Xdr.ShapeProperties(
                new A.Transform2D(new A.Offset { X = 0, Y = 0 }, new A.Extents { Cx = 0, Cy = 0 }),
                new A.PresetGeometry(new A.AdjustValueList()) { Preset = A.ShapeTypeValues.Rectangle },
                new A.SolidFill(new A.PresetColor { Val = A.PresetColorValues.White }),
                new A.Outline(new A.SolidFill(new A.PresetColor { Val = A.PresetColorValues.Gray }))),
            new Xdr.TextBody(
                new A.BodyProperties { Anchor = A.TextAnchoringTypeValues.Center },
                new A.ListStyle(),
                new A.Paragraph(
                    new A.ParagraphProperties { Alignment = A.TextAlignmentTypeValues.Center },
                    new A.Run(new A.RunProperties { Language = "en-US", FontSize = 1100 }, new A.Text("This chart needs Excel 2016 or later.")))))
        { Macro = "", TextLink = "" };
        var content = new AlternateContent(choice, new AlternateContentFallback(note));
        content.AddNamespaceDeclaration("mc", "http://schemas.openxmlformats.org/markup-compatibility/2006");
        return content;
    }

    private static Xdr.Picture Picture(DrawingsPart part, M.Drawing d, uint id, IReadOnlyDictionary<string, M.ImageAsset> images, Dictionary<string, string> imageParts)
    {
        var picture = d.Picture;
        if (!images.TryGetValue(picture.ImageId, out var asset))
        {
            throw new ArgumentException($"Picture \"{d.Name}\" references image '{picture.ImageId}', which is not in the workbook's images.");
        }
        if (!imageParts.TryGetValue(asset.Id, out var relId))
        {
            var type = asset.ContentType switch
            {
                "image/png" => ImagePartType.Png,
                "image/jpeg" => ImagePartType.Jpeg,
                "image/gif" => ImagePartType.Gif,
                var other => throw new ArgumentException($"Image content type '{other}' is not supported in workbooks. Use PNG, JPEG or GIF."),
            };
            var imagePart = part.AddImagePart(type);
            using (var stream = new MemoryStream(asset.Data.ToByteArray()))
            {
                imagePart.FeedData(stream);
            }
            relId = part.GetIdOfPart(imagePart);
            imageParts[asset.Id] = relId;
        }
        return new Xdr.Picture(
            new Xdr.NonVisualPictureProperties(
                NonVisual(d, id, "Picture"),
                new Xdr.NonVisualPictureDrawingProperties(new A.PictureLocks { NoChangeAspect = true })),
            new Xdr.BlipFill(new A.Blip { Embed = relId }, new A.Stretch(new A.FillRectangle())),
            new Xdr.ShapeProperties(
                new A.Transform2D(new A.Offset { X = 0, Y = 0 }, new A.Extents { Cx = 0, Cy = 0 }),
                new A.PresetGeometry(new A.AdjustValueList()) { Preset = A.ShapeTypeValues.Rectangle }));
    }
}
