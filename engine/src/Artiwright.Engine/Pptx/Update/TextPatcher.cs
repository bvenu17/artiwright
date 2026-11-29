using DocumentFormat.OpenXml;
using Artiwright.Engine.Pptx.Write;
using A = DocumentFormat.OpenXml.Drawing;
using M = Artiwright.Model.V1;

namespace Artiwright.Engine.Pptx.Update;

/// <summary>Puts a child element in its place among its siblings, in schema order.</summary>
internal static class Children
{
    /// <summary>
    /// Replaces the children <paramref name="matches"/> selects with <paramref name="replacement"/>
    /// (or removes them when it is null), inserting it before the first sibling that comes later in
    /// <paramref name="order"/> (local names). Siblings not in the order list stay where they are.
    /// </summary>
    public static void Set(OpenXmlElement parent, OpenXmlElement? replacement, Func<OpenXmlElement, bool> matches, string[] order)
    {
        var existing = parent.ChildElements.Where(matches).ToList();
        if (replacement is null)
        {
            foreach (var e in existing) e.Remove();
            return;
        }
        if (existing.Count > 0)
        {
            existing[0].InsertBeforeSelf(replacement);
            foreach (var e in existing) e.Remove();
            return;
        }
        var rank = Array.IndexOf(order, replacement.LocalName);
        var before = parent.ChildElements.FirstOrDefault(c => Array.IndexOf(order, c.LocalName) > rank);
        if (before is not null) before.InsertBeforeSelf(replacement);
        else parent.AppendChild(replacement);
    }

    public static readonly string[] Fills = ["noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill"];

    /// <summary>CT_ShapeProperties child order.</summary>
    public static readonly string[] ShapeProperties =
        ["xfrm", "custGeom", "prstGeom", "noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill", "ln", "effectLst", "effectDag", "scene3d", "sp3d", "extLst"];

    /// <summary>CT_TextBody child order.</summary>
    public static readonly string[] TextBody = ["bodyPr", "lstStyle", "p"];

    /// <summary>CT_TableCellProperties child order.</summary>
    public static readonly string[] CellProperties =
        ["lnL", "lnR", "lnT", "lnB", "lnTlToBr", "lnBlToTr", "cell3D", "noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill", "headers", "extLst"];
}

/// <summary>
/// Updates a text body in place: unchanged paragraphs stay as they were, paragraphs whose only
/// change is their text keep their runs' formatting (and anything the model does not cover), and
/// the rest are written from the model.
/// </summary>
internal static class TextPatcher
{
    // Body properties the model covers; others (rtlCol, rot, spcFirstLastPara, …) are kept.
    private static readonly HashSet<string> ModeledBodyAttributes = ["lIns", "tIns", "rIns", "bIns", "anchor", "wrap", "numCol", "spcCol", "vert"];

    public static void Patch(OpenXmlCompositeElement body, M.TextBody? original, M.TextBody? model, TextBodyWriter writer, bool isTextBox, bool math = true)
    {
        original ??= new M.TextBody();
        model ??= new M.TextBody();
        if (!Equals(original.Body, model.Body)) PatchBodyProperties(body, model.Body, isTextBox);
        if (!original.ListStyle.SequenceEqual(model.ListStyle))
        {
            Children.Set(body, writer.ListStyleElement(model.ListStyle), c => c is A.ListStyle, Children.TextBody);
        }
        if (original.Paragraphs.SequenceEqual(model.Paragraphs)) return;

        var xml = body.Elements<A.Paragraph>().ToList();
        var count = Math.Max(xml.Count, model.Paragraphs.Count);
        OpenXmlElement? last = null;
        for (var i = 0; i < count; i++)
        {
            var existing = i < xml.Count ? xml[i] : null;
            var before = i < original.Paragraphs.Count ? original.Paragraphs[i] : null;
            if (i >= model.Paragraphs.Count)
            {
                existing?.Remove();
                continue;
            }
            var after = model.Paragraphs[i];
            OpenXmlElement result;
            if (existing is not null && before is not null && before.Equals(after))
            {
                result = existing;
            }
            else if (existing is not null && before is not null && SameShape(before, after) && Retext(existing, after))
            {
                result = existing;
            }
            else
            {
                result = writer.ParagraphElement(after, math);
                if (existing is not null)
                {
                    existing.InsertBeforeSelf(result);
                    existing.Remove();
                }
                else if (last is not null)
                {
                    last.InsertAfterSelf(result);
                }
                else
                {
                    body.AppendChild(result);
                }
            }
            last = result;
        }
        // A text body needs at least one paragraph.
        if (!body.Elements<A.Paragraph>().Any()) body.AppendChild(writer.ParagraphElement(new M.Paragraph(), false));
    }

    private static void PatchBodyProperties(OpenXmlCompositeElement body, M.BodyProps? props, bool isTextBox)
    {
        var fresh = TextBodyWriter.BodyPropertiesElement(props, isTextBox);
        if (body.GetFirstChild<A.BodyProperties>() is { } old)
        {
            foreach (var attr in old.GetAttributes())
            {
                if (!ModeledBodyAttributes.Contains(attr.LocalName) && fresh.GetAttributes().All(a => a.LocalName != attr.LocalName))
                {
                    fresh.SetAttribute(attr);
                }
            }
            // Keep children the model does not cover (text warp before the autofit, 3-D after it).
            foreach (var child in old.ChildElements)
            {
                if (child is A.NoAutoFit or A.NormalAutoFit or A.ShapeAutoFit) continue;
                var clone = child.CloneNode(true);
                if (child.LocalName == "prstTxWarp") fresh.PrependChild(clone);
                else fresh.AppendChild(clone);
            }
        }
        Children.Set(body, fresh, c => c is A.BodyProperties, Children.TextBody);
    }

    /// <summary>Two paragraphs that differ at most in their runs' text.</summary>
    private static bool SameShape(M.Paragraph a, M.Paragraph b)
    {
        if (a.Math.Length > 0 || b.Math.Length > 0 || a.Runs.Count != b.Runs.Count) return false;
        var x = a.Clone();
        var y = b.Clone();
        foreach (var r in x.Runs) r.Text = "";
        foreach (var r in y.Runs) r.Text = "";
        return x.Equals(y);
    }

    /// <summary>Sets the text of each run-like child in order (a:r, a:br, a:fld), keeping everything else.</summary>
    private static bool Retext(A.Paragraph paragraph, M.Paragraph model)
    {
        var runs = paragraph.ChildElements.Where(c => c is A.Run or A.Break or A.Field).ToList();
        if (runs.Count != model.Runs.Count) return false;
        for (var i = 0; i < runs.Count; i++)
        {
            switch (runs[i])
            {
                case A.Run run:
                    (run.Text ??= new A.Text()).Text = model.Runs[i].Text;
                    break;
                case A.Field field:
                    (field.Text ??= new A.Text()).Text = model.Runs[i].Text;
                    break;
            }
        }
        return true;
    }
}
