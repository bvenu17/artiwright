using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using Artiwright.Engine.Pptx.Read;
using A = DocumentFormat.OpenXml.Drawing;
using M = Artiwright.Model.V1;

namespace Artiwright.Engine.Pptx.Update;

/// <summary>
/// SmartArt text edits: each changed node's text in the diagram data (what PowerPoint lays the
/// SmartArt out from) and in the drawn shapes that show it (what other programs display), keeping
/// each paragraph's formatting.
/// </summary>
internal static class SmartArtPatcher
{
    public static void Patch(OpenXmlPart slide, OpenXmlElement frame, M.Element original, M.Element model)
    {
        var before = original.SmartArt.ToDictionary(n => n.ModelId, n => n.Text, StringComparer.Ordinal);
        var changed = model.SmartArt
            .Where(n => before.TryGetValue(n.ModelId, out var old) && old != n.Text)
            .ToDictionary(n => n.ModelId, n => n.Text, StringComparer.Ordinal);
        if (changed.Count == 0) return;
        var dataRid = frame.Descendants().FirstOrDefault(d => d.LocalName == "relIds")?.GetAttributes().FirstOrDefault(a => a.LocalName == "dm").Value;
        if (dataRid is null || Part(slide, dataRid) is not { RootElement: { } data }) return;
        foreach (var pt in data.Descendants().Where(d => d.LocalName == "pt").ToList())
        {
            var id = pt.GetAttributes().FirstOrDefault(a => a.LocalName == "modelId").Value;
            if (id is null || !changed.TryGetValue(id, out var text)) continue;
            if (pt.ChildElements.FirstOrDefault(c => c.LocalName == "t") is OpenXmlCompositeElement body) SetText(body, text);
            // A node still marked as a placeholder shows its text only as a prompt: with real text it is not one.
            if (text.Length > 0 && pt.ChildElements.FirstOrDefault(c => c.LocalName == "prSet") is { } prSet)
            {
                prSet.RemoveAttribute("phldr", "");
            }
        }
        data.Save();
        // The drawn shapes: dsp:sp modelId names a presentation point, which names its node.
        var (_, presToNode) = ElementReader.SmartArtNodes(data);
        var drawingRid = data.Descendants().FirstOrDefault(d => d.LocalName == "dataModelExt")?.GetAttributes().FirstOrDefault(a => a.LocalName == "relId").Value;
        if (drawingRid is null || Part(slide, drawingRid) is not { RootElement: { } drawing }) return;
        foreach (var sp in drawing.Descendants().Where(d => d.LocalName == "sp").ToList())
        {
            var presId = sp.GetAttributes().FirstOrDefault(a => a.LocalName == "modelId").Value;
            if (presId is null || !presToNode.TryGetValue(presId, out var nodeId) || !changed.TryGetValue(nodeId, out var text)) continue;
            if (sp.ChildElements.FirstOrDefault(c => c.LocalName == "txBody") is OpenXmlCompositeElement body) SetText(body, text);
        }
        drawing.Save();
    }

    private static OpenXmlPart? Part(OpenXmlPart slide, string rid)
    {
        try { return slide.GetPartById(rid); }
        catch (ArgumentOutOfRangeException) { return null; }
    }

    /// <summary>One paragraph per line; each keeps its first run's look, extra lines copy the last paragraph.</summary>
    private static void SetText(OpenXmlCompositeElement body, string text)
    {
        var lines = text.Split('\n');
        var paragraphs = body.Elements<A.Paragraph>().ToList();
        if (paragraphs.Count == 0)
        {
            paragraphs.Add(body.AppendChild(new A.Paragraph()));
        }
        for (var i = 0; i < lines.Length; i++)
        {
            A.Paragraph p;
            if (i < paragraphs.Count)
            {
                p = paragraphs[i];
            }
            else
            {
                p = (A.Paragraph)paragraphs[^1].CloneNode(true);
                body.InsertAfter(p, i == paragraphs.Count ? paragraphs[^1] : body.Elements<A.Paragraph>().Last());
                paragraphs.Add(p);
            }
            var runs = p.Elements<A.Run>().ToList();
            foreach (var extra in p.ChildElements.Where(c => c is A.Break or A.Field).ToList()) extra.Remove();
            if (runs.Count == 0)
            {
                var run = new A.Run(new A.Text(lines[i]));
                if (p.GetFirstChild<A.EndParagraphRunProperties>() is { } end) p.InsertBefore(run, end);
                else p.AppendChild(run);
                continue;
            }
            runs[0].Text = new A.Text(lines[i]);
            foreach (var r in runs.Skip(1)) r.Remove();
        }
        foreach (var p in paragraphs.Skip(lines.Length)) p.Remove();
    }
}
