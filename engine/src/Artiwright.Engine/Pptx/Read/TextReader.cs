using DocumentFormat.OpenXml;
using A = DocumentFormat.OpenXml.Drawing;
using M = Artiwright.Model.V1;

namespace Artiwright.Engine.Pptx.Read;

/// <summary>Reads text bodies (p:txBody, a:txBody), list styles and master text styles.</summary>
internal sealed class TextReader(DrawingReader drawing, Func<string, string?> hyperlink)
{
    private const string A14 = "http://schemas.microsoft.com/office/drawing/2010/main";
    private const string MathNs = "http://schemas.openxmlformats.org/officeDocument/2006/math";

    public M.TextBody Body(OpenXmlCompositeElement body)
    {
        var result = new M.TextBody();
        if (body.GetFirstChild<A.BodyProperties>() is { } bodyPr && BodyProps(bodyPr) is { } props && !props.Equals(new M.BodyProps()))
        {
            result.Body = props;
        }
        if (body.GetFirstChild<A.ListStyle>() is { } list)
        {
            result.ListStyle.AddRange(Levels(list));
        }
        foreach (var p in body.Elements<A.Paragraph>())
        {
            result.Paragraphs.Add(Paragraph(p));
        }
        return result;
    }

    private static M.BodyProps BodyProps(A.BodyProperties b)
    {
        var props = new M.BodyProps();
        if (b.LeftInset?.Value is { } l) props.InsetLeft = l;
        if (b.TopInset?.Value is { } t) props.InsetTop = t;
        if (b.RightInset?.Value is { } r) props.InsetRight = r;
        if (b.BottomInset?.Value is { } bo) props.InsetBottom = bo;
        props.Anchor = b.Anchor?.InnerText switch
        {
            "t" => M.VerticalAnchor.Top,
            "ctr" => M.VerticalAnchor.Middle,
            "b" => M.VerticalAnchor.Bottom,
            "just" or "dist" => M.VerticalAnchor.Middle,
            _ => M.VerticalAnchor.Unspecified,
        };
        props.NoWrap = b.Wrap?.InnerText == "none";
        if (b.GetFirstChild<A.NormalAutoFit>() is { } normal)
        {
            props.AutoFit = M.AutoFit.ShrinkText;
            // What PowerPoint shows: the stored scale, 100% when none is stored.
            props.FontScale = normal.FontScale?.Value ?? 100_000;
            props.LineSpacingReduction = normal.LineSpaceReduction?.Value ?? 0;
        }
        else if (b.GetFirstChild<A.ShapeAutoFit>() is not null) props.AutoFit = M.AutoFit.ResizeShape;
        else if (b.GetFirstChild<A.NoAutoFit>() is not null) props.AutoFit = M.AutoFit.None;
        if (b.ColumnCount?.Value is { } cols) props.Columns = cols;
        if (b.ColumnSpacing?.Value is { } spc) props.ColumnSpacing = spc;
        if (b.Vertical?.InnerText is { Length: > 0 } vert && vert != "horz") props.Vertical = vert;
        return props;
    }

    private static readonly string[] LevelNames = ["lvl1pPr", "lvl2pPr", "lvl3pPr", "lvl4pPr", "lvl5pPr", "lvl6pPr", "lvl7pPr", "lvl8pPr", "lvl9pPr"];

    /// <summary>Levels 1..n of a list style (a:lstStyle, p:bodyStyle, …), with empty entries for gaps.</summary>
    public List<M.LevelStyle> Levels(OpenXmlElement list)
    {
        var levels = new M.LevelStyle?[9];
        foreach (var child in list.ChildElements)
        {
            var i = Array.IndexOf(LevelNames, child.LocalName);
            if (i >= 0 && child is A.TextParagraphPropertiesType props)
            {
                levels[i] = Level(props);
            }
        }
        var last = Array.FindLastIndex(levels, l => l is not null);
        return [.. levels.Take(last + 1).Select(l => l ?? new M.LevelStyle())];
    }

    public M.LevelStyle Level(A.TextParagraphPropertiesType props)
    {
        var style = new M.LevelStyle { Align = Align(props.Alignment?.InnerText) };
        var paragraph = ParagraphProps(props);
        if (paragraph is not null) style.Paragraph = paragraph;
        if (props.GetFirstChild<A.DefaultRunProperties>() is { } def && RunProps(def) is { } run)
        {
            style.Run = run;
        }
        return style;
    }

    private M.Paragraph Paragraph(A.Paragraph p)
    {
        var result = new M.Paragraph();
        if (p.ParagraphProperties is { } pPr)
        {
            result.Align = Align(pPr.Alignment?.InnerText);
            if (ParagraphProps(pPr) is { } props) result.Props = props;
        }
        foreach (var child in p.ChildElements)
        {
            switch (child)
            {
                case A.Run run:
                    result.Runs.Add(Run(run.Text?.Text ?? "", run.RunProperties));
                    break;
                case A.Break br:
                    var lineBreak = new M.Run { LineBreak = true };
                    if (RunProps(br.RunProperties) is { } brProps) lineBreak.Props = brProps;
                    result.Runs.Add(lineBreak);
                    break;
                case A.Field field:
                    var fieldRun = Run(field.Text?.Text ?? "", field.RunProperties);
                    var type = field.Type?.Value ?? "";
                    if (type == "slidenum") fieldRun.Field = "slidenum";
                    else if (type.StartsWith("datetime", StringComparison.Ordinal)) fieldRun.Field = "datetime";
                    result.Runs.Add(fieldRun);
                    break;
                case A.EndParagraphRunProperties end:
                    if (RunProps(end) is { } endProps) result.EndProps = endProps;
                    break;
                case AlternateContent alternate:
                    Math(alternate, result);
                    break;
                default:
                    if (child.LocalName == "m" && child.NamespaceUri == A14)
                    {
                        result.Math = OMath(child) ?? "";
                    }
                    break;
            }
        }
        return result;
    }

    /// <summary>An equation: a14:m in the Choice, its plain-text runs in the Fallback.</summary>
    private void Math(AlternateContent alternate, M.Paragraph paragraph)
    {
        var choice = alternate.GetFirstChild<AlternateContentChoice>();
        var math = choice?.ChildElements.FirstOrDefault(c => c.LocalName == "m" && c.NamespaceUri == A14);
        if (math is not null)
        {
            paragraph.Math = OMath(math) ?? "";
        }
        var fallback = alternate.GetFirstChild<AlternateContentFallback>();
        foreach (var child in fallback?.ChildElements ?? Enumerable.Empty<OpenXmlElement>())
        {
            if (child is A.Run run) paragraph.Runs.Add(Run(run.Text?.Text ?? "", run.RunProperties));
        }
    }

    /// <summary>The children of the first m:oMath, as XML (the model's equation form).</summary>
    private static string? OMath(OpenXmlElement a14m)
    {
        var xml = a14m.InnerXml;
        if (xml.Length == 0) return null;
        try
        {
            var doc = System.Xml.Linq.XElement.Parse($"<root xmlns:m=\"{MathNs}\">{xml}</root>");
            var oMath = doc.Descendants(System.Xml.Linq.XName.Get("oMath", MathNs)).FirstOrDefault();
            if (oMath is null) return null;
            // Drop the a:rPr Office adds inside math runs; the paragraph end properties carry the style.
            foreach (var rPr in oMath.Descendants().Where(e => e.Name.LocalName == "rPr" && e.Name.NamespaceName == "http://schemas.openxmlformats.org/drawingml/2006/main").ToList())
            {
                rPr.Remove();
            }
            return string.Concat(oMath.Nodes().Select(n => n.ToString(System.Xml.Linq.SaveOptions.DisableFormatting)));
        }
        catch (System.Xml.XmlException)
        {
            return null;
        }
    }

    private M.Run Run(string text, A.TextCharacterPropertiesType? rPr)
    {
        var run = new M.Run { Text = text };
        if (RunProps(rPr) is { } props) run.Props = props;
        return run;
    }

    private static M.ParagraphAlign Align(string? value) => value switch
    {
        "l" => M.ParagraphAlign.Left,
        "ctr" => M.ParagraphAlign.Center,
        "r" => M.ParagraphAlign.Right,
        "just" or "dist" or "justLow" or "thaiDist" => M.ParagraphAlign.Justify,
        _ => M.ParagraphAlign.Unspecified,
    };

    private M.ParagraphProps? ParagraphProps(A.TextParagraphPropertiesType p)
    {
        var props = new M.ParagraphProps();
        var any = false;
        if (p.Level?.Value is { } level) { props.Level = level; any = true; }
        if (p.LeftMargin?.Value is { } marL) { props.MarginLeft = marL; any = true; }
        if (p.Indent?.Value is { } indent) { props.Indent = indent; any = true; }
        if (Spacing(p.GetFirstChild<A.LineSpacing>()) is { } ln) { props.LineSpacing = ln; any = true; }
        if (Spacing(p.GetFirstChild<A.SpaceBefore>()) is { } before) { props.SpaceBefore = before; any = true; }
        if (Spacing(p.GetFirstChild<A.SpaceAfter>()) is { } after) { props.SpaceAfter = after; any = true; }
        if (Bullet(p) is { } bullet) { props.Bullet = bullet; any = true; }
        return any ? props : null;
    }

    private static M.Spacing? Spacing(OpenXmlElement? spacing)
    {
        if (spacing is null) return null;
        if (spacing.GetFirstChild<A.SpacingPercent>() is { Val.Value: var pct }) return new M.Spacing { Percent = pct };
        if (spacing.GetFirstChild<A.SpacingPoints>() is { Val.Value: var pts }) return new M.Spacing { Points = pts };
        return null;
    }

    private M.Bullet? Bullet(A.TextParagraphPropertiesType p)
    {
        var bullet = new M.Bullet();
        var any = false;
        if (p.GetFirstChild<A.BulletColor>() is { } color && drawing.ColorIn(color) is { } c) { bullet.Color = c; any = true; }
        if (p.GetFirstChild<A.BulletSizePercentage>() is { Val.Value: var size }) { bullet.SizePercent = size; any = true; }
        if (p.GetFirstChild<A.BulletFont>() is { Typeface.Value: { } font }) { bullet.Font = font; any = true; }
        if (p.GetFirstChild<A.NoBullet>() is not null) { bullet.None = new M.NoBullet(); any = true; }
        else if (p.GetFirstChild<A.CharacterBullet>() is { } ch) { bullet.Char = new M.CharBullet { Char = ch.Char?.Value ?? "•" }; any = true; }
        else if (p.GetFirstChild<A.AutoNumberedBullet>() is { } num)
        {
            bullet.AutoNumber = new M.AutoNumberBullet { Scheme = num.Type?.InnerText ?? "arabicPeriod" };
            if (num.StartAt?.Value is { } start) bullet.AutoNumber.StartAt = start;
            any = true;
        }
        else if (p.GetFirstChild<A.PictureBullet>() is not null) { bullet.Char = new M.CharBullet { Char = "•" }; any = true; }
        return any ? bullet : null;
    }

    public M.RunProps? RunProps(A.TextCharacterPropertiesType? r)
    {
        if (r is null) return null;
        var props = new M.RunProps();
        var any = false;
        if (r.FontSize?.Value is { } sz) { props.Size = sz; any = true; }
        if (r.Bold?.Value is { } b) { props.Bold = b; any = true; }
        if (r.Italic?.Value is { } i) { props.Italic = i; any = true; }
        if (r.Underline?.InnerText is { Length: > 0 } u) { props.Underline = u; any = true; }
        if (r.Strike?.InnerText is { Length: > 0 } s) { props.Strike = s; any = true; }
        if (r.Baseline?.Value is { } baseline) { props.Baseline = baseline; any = true; }
        if (r.Spacing?.Value is { } spc) { props.Spacing = spc; any = true; }
        if (r.Capital?.InnerText is { Length: > 0 } cap) { props.Caps = cap; any = true; }
        foreach (var child in r.ChildElements)
        {
            switch (child)
            {
                case A.SolidFill solid when drawing.ColorIn(solid) is { } color:
                    props.Color = color;
                    any = true;
                    break;
                case A.GradientFill gradient when gradient.GradientStopList?.GetFirstChild<A.GradientStop>() is { } stop && drawing.ColorIn(stop) is { } first:
                    props.Color = first;
                    any = true;
                    break;
                case A.NoFill:
                    props.Color = new M.Color { Rgb = "FFFFFF", Alpha = 0 };
                    any = true;
                    break;
                case A.Highlight highlight when drawing.ColorIn(highlight) is { } h:
                    props.Highlight = h;
                    any = true;
                    break;
                case A.LatinFont { Typeface.Value: { Length: > 0 } latin }:
                    props.LatinFont = latin;
                    any = true;
                    break;
                case A.EastAsianFont { Typeface.Value: { Length: > 0 } ea }:
                    props.EastAsianFont = ea;
                    any = true;
                    break;
                case A.ComplexScriptFont { Typeface.Value: { Length: > 0 } cs }:
                    props.ComplexFont = cs;
                    any = true;
                    break;
                case A.HyperlinkOnClick click when click.Id?.Value is { Length: > 0 } rid && hyperlink(rid) is { } url:
                    props.Link = new M.Hyperlink { Url = url, Tooltip = click.Tooltip?.Value ?? "" };
                    any = true;
                    break;
            }
        }
        return any ? props : null;
    }
}
