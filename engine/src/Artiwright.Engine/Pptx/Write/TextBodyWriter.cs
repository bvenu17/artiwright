using Artiwright.Engine.Common;
using A = DocumentFormat.OpenXml.Drawing;
using M = Artiwright.Model.V1;
using P = DocumentFormat.OpenXml.Presentation;

namespace Artiwright.Engine.Pptx.Write;

/// <summary>
/// Writes text bodies. Holds the per-slide callback that turns hyperlink URLs into relationship ids.
/// </summary>
internal sealed class TextBodyWriter(Func<Uri, string> hyperlinkRelationship)
{
    /// <summary>
    /// A shape's text body (p:txBody). With <paramref name="math"/>, paragraphs that hold an equation
    /// are written as one (a14:m); without, as their plain-text runs (the fallback).
    /// </summary>
    public P.TextBody Body(M.TextBody? text, bool isTextBox, bool math = false) => Fill(new P.TextBody(), text, isTextBox, math);

    /// <summary>One paragraph (a:p), for updating text inside an existing body.</summary>
    public A.Paragraph ParagraphElement(M.Paragraph paragraph, bool math) =>
        math && paragraph.Math.Length > 0 ? MathParagraph(paragraph) : Paragraph(paragraph);

    /// <summary>Body properties (a:bodyPr), for updating an existing body.</summary>
    public static A.BodyProperties BodyPropertiesElement(M.BodyProps? props, bool isTextBox) => BodyProperties(props, isTextBox);

    /// <summary>A list style (a:lstStyle), for updating an existing body.</summary>
    public A.ListStyle ListStyleElement(IList<M.LevelStyle>? levels) => ListStyle(levels);

    /// <summary>A table cell's text body (a:txBody).</summary>
    public A.TextBody CellBody(M.TextBody? text) => Fill(new A.TextBody(), text, isTextBox: false);

    private T Fill<T>(T body, M.TextBody? text, bool isTextBox, bool math = false) where T : DocumentFormat.OpenXml.OpenXmlCompositeElement
    {
        body.AppendChild(BodyProperties(text?.Body, isTextBox));
        body.AppendChild(ListStyle(text?.ListStyle));
        var paragraphs = text?.Paragraphs ?? [];
        if (paragraphs.Count == 0)
        {
            body.AppendChild(new A.Paragraph(new A.EndParagraphRunProperties { Language = "en-US" }));
            return body;
        }
        foreach (var paragraph in paragraphs)
        {
            body.AppendChild(math && paragraph.Math.Length > 0 ? MathParagraph(paragraph) : Paragraph(paragraph));
        }
        return body;
    }

    private static readonly Func<A.TextParagraphPropertiesType>[] Levels =
    [
        () => new A.Level1ParagraphProperties(), () => new A.Level2ParagraphProperties(), () => new A.Level3ParagraphProperties(),
        () => new A.Level4ParagraphProperties(), () => new A.Level5ParagraphProperties(), () => new A.Level6ParagraphProperties(),
        () => new A.Level7ParagraphProperties(), () => new A.Level8ParagraphProperties(), () => new A.Level9ParagraphProperties(),
    ];

    /// <summary>a:lstStyle: per-level defaults that override the master for this text body.</summary>
    private A.ListStyle ListStyle(IList<M.LevelStyle>? levels)
    {
        var list = new A.ListStyle();
        for (var i = 0; i < Math.Min(9, levels?.Count ?? 0); i++)
        {
            list.AppendChild(LevelStyle(Levels[i](), levels![i]));
        }
        return list;
    }

    private static A.BodyProperties BodyProperties(M.BodyProps? props, bool isTextBox)
    {
        var result = new A.BodyProperties { RightToLeftColumns = false };
        result.Wrap = props is { NoWrap: true } ? A.TextWrappingValues.None : A.TextWrappingValues.Square;
        if (props is not null)
        {
            if (props.HasInsetLeft) result.LeftInset = Emu32(props.InsetLeft);
            if (props.HasInsetTop) result.TopInset = Emu32(props.InsetTop);
            if (props.HasInsetRight) result.RightInset = Emu32(props.InsetRight);
            if (props.HasInsetBottom) result.BottomInset = Emu32(props.InsetBottom);
            if (props.HasColumns) result.ColumnCount = Math.Clamp(props.Columns, 1, 16);
            if (props.HasColumnSpacing) result.ColumnSpacing = Emu32(props.ColumnSpacing);
            if (props.Vertical.Length > 0) result.Vertical = Enums.Check(new A.TextVerticalValues(props.Vertical), "vertical text");
            result.Anchor = props.Anchor switch
            {
                M.VerticalAnchor.Top => A.TextAnchoringTypeValues.Top,
                M.VerticalAnchor.Middle => A.TextAnchoringTypeValues.Center,
                M.VerticalAnchor.Bottom => A.TextAnchoringTypeValues.Bottom,
                _ => null,
            };
        }

        // Text boxes grow with their text unless told otherwise, like PowerPoint's text box tool.
        var autoFit = props?.AutoFit ?? M.AutoFit.Unspecified;
        if (autoFit == M.AutoFit.Unspecified && isTextBox)
        {
            autoFit = M.AutoFit.ResizeShape;
        }
        switch (autoFit)
        {
            case M.AutoFit.None:
                result.AppendChild(new A.NoAutoFit());
                break;
            case M.AutoFit.ShrinkText:
                var normal = new A.NormalAutoFit();
                if (props is { HasFontScale: true } && props.FontScale < 100_000) normal.FontScale = Math.Clamp(props.FontScale, 1_000, 100_000);
                if (props is { HasLineSpacingReduction: true } && props.LineSpacingReduction > 0) normal.LineSpaceReduction = Math.Clamp(props.LineSpacingReduction, 0, 20_000);
                result.AppendChild(normal);
                break;
            case M.AutoFit.ResizeShape:
                result.AppendChild(new A.ShapeAutoFit());
                break;
        }
        return result;
    }

    public const string MathNamespace = "http://schemas.openxmlformats.org/officeDocument/2006/math";
    private const string A14Namespace = "http://schemas.microsoft.com/office/drawing/2010/main";

    /// <summary>A display equation: a14:m holding m:oMathPara, as PowerPoint writes equations in text.</summary>
    private A.Paragraph MathParagraph(M.Paragraph paragraph)
    {
        var result = new A.Paragraph();
        if (ParagraphProperties(paragraph) is { } pPr)
        {
            result.AppendChild(pPr);
        }
        var justify = paragraph.Align switch
        {
            M.ParagraphAlign.Left => "left",
            M.ParagraphAlign.Right => "right",
            _ => "centerGroup",
        };
        var omml =
            $"<m:oMathPara xmlns:m=\"{MathNamespace}\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\">" +
            $"<m:oMathParaPr><m:jc m:val=\"{justify}\"/></m:oMathParaPr><m:oMath>{paragraph.Math}</m:oMath></m:oMathPara>";
        DocumentFormat.OpenXml.Math.Paragraph para;
        try
        {
            // Parsed now, so bad XML fails here and not in PowerPoint.
            para = new DocumentFormat.OpenXml.Math.Paragraph(omml);
            _ = para.ChildElements.Count;
        }
        catch (System.Xml.XmlException ex)
        {
            throw new ArgumentException($"The equation's OMML is not well-formed XML: {ex.Message}");
        }
        // Each math run carries the paragraph's text properties (size, color, font) as a:rPr after
        // m:rPr, where PowerPoint reads them.
        foreach (var mathRun in para.Descendants<DocumentFormat.OpenXml.Math.Run>().ToList())
        {
            var props = RunProperties<A.RunProperties>(paragraph.EndProps);
            if (mathRun.GetFirstChild<DocumentFormat.OpenXml.Math.RunProperties>() is { } mPr)
            {
                mPr.InsertAfterSelf(props);
            }
            else
            {
                mathRun.PrependChild(props);
            }
        }
        // The SDK models a14:m as a leaf, so it is written as XML.
        var math = new DocumentFormat.OpenXml.OpenXmlUnknownElement("a14", "m", A14Namespace) { InnerXml = para.OuterXml };
        result.AppendChild(math);
        result.AppendChild(RunProperties<A.EndParagraphRunProperties>(paragraph.EndProps));
        return result;
    }

    private A.Paragraph Paragraph(M.Paragraph paragraph)
    {
        var result = new A.Paragraph();
        if (ParagraphProperties(paragraph) is { } pPr)
        {
            result.AppendChild(pPr);
        }
        foreach (var run in paragraph.Runs)
        {
            if (run.LineBreak)
            {
                result.AppendChild(new A.Break(RunProperties<A.RunProperties>(run.Props)));
            }
            else if (run.Field.Length > 0)
            {
                result.AppendChild(Field(run));
            }
            else
            {
                result.AppendChild(new A.Run(RunProperties<A.RunProperties>(run.Props), new A.Text(run.Text)));
            }
        }
        result.AppendChild(RunProperties<A.EndParagraphRunProperties>(paragraph.EndProps));
        return result;
    }

    private static A.ParagraphProperties? ParagraphProperties(M.Paragraph paragraph)
    {
        if (paragraph.Props is null && paragraph.Align == M.ParagraphAlign.Unspecified)
        {
            return null;
        }
        return LevelProperties(new A.ParagraphProperties(), paragraph.Props, paragraph.Align);
    }

    /// <summary>Master text style for one level (a:lvlNpPr with its a:defRPr).</summary>
    public T LevelStyle<T>(T target, M.LevelStyle style) where T : A.TextParagraphPropertiesType
    {
        LevelProperties(target, style.Paragraph, style.Align);
        target.AppendChild(RunProperties<A.DefaultRunProperties>(style.Run));
        return target;
    }

    private static T LevelProperties<T>(T result, M.ParagraphProps? props, M.ParagraphAlign alignment) where T : A.TextParagraphPropertiesType
    {
        var align = alignment switch
        {
            M.ParagraphAlign.Left => A.TextAlignmentTypeValues.Left,
            M.ParagraphAlign.Center => A.TextAlignmentTypeValues.Center,
            M.ParagraphAlign.Right => A.TextAlignmentTypeValues.Right,
            M.ParagraphAlign.Justify => A.TextAlignmentTypeValues.Justified,
            _ => (A.TextAlignmentTypeValues?)null,
        };
        if (align is not null) result.Alignment = align;
        if (props is null) return result;

        if (props.HasLevel) result.Level = Math.Clamp(props.Level, 0, 8);
        if (props.HasMarginLeft) result.LeftMargin = Emu32(props.MarginLeft);
        // Indent may be negative: a hanging indent puts the bullet left of the text.
        if (props.HasIndent) result.Indent = (int)Math.Clamp(props.Indent, -51_206_400, 51_206_400);

        // CT_TextParagraphProperties child order: lnSpc, spcBef, spcAft, buClr, buSzPct, buFont, bullet.
        if (Spacing<A.LineSpacing>(props.LineSpacing) is { } ln) result.AppendChild(ln);
        if (Spacing<A.SpaceBefore>(props.SpaceBefore) is { } before) result.AppendChild(before);
        if (Spacing<A.SpaceAfter>(props.SpaceAfter) is { } after) result.AppendChild(after);
        if (props.Bullet is { } bullet)
        {
            if (bullet.Color is not null) result.AppendChild(new A.BulletColor(DrawingMapper.Color(bullet.Color)));
            if (bullet.HasSizePercent) result.AppendChild(new A.BulletSizePercentage { Val = Math.Clamp(bullet.SizePercent, 25_000, 400_000) });
            if (bullet.Font.Length > 0) result.AppendChild(new A.BulletFont { Typeface = bullet.Font });
            switch (bullet.KindCase)
            {
                case M.Bullet.KindOneofCase.None_: // "None" (no underscore) means unset
                    result.AppendChild(new A.NoBullet());
                    break;
                case M.Bullet.KindOneofCase.Char:
                    result.AppendChild(new A.CharacterBullet { Char = bullet.Char.Char.Length > 0 ? bullet.Char.Char : "•" });
                    break;
                case M.Bullet.KindOneofCase.AutoNumber:
                    var number = new A.AutoNumberedBullet
                    {
                        Type = Enums.Check(new A.TextAutoNumberSchemeValues(
                            bullet.AutoNumber.Scheme.Length > 0 ? bullet.AutoNumber.Scheme : "arabicPeriod"), "auto-number scheme"),
                    };
                    if (bullet.AutoNumber.HasStartAt) number.StartAt = Math.Clamp(bullet.AutoNumber.StartAt, 1, 32767);
                    result.AppendChild(number);
                    break;
            }
        }
        return result;
    }

    private int fieldCount;

    private A.Field Field(M.Run run)
    {
        var type = run.Field switch
        {
            "slidenum" => "slidenum",
            "datetime" => "datetime1",
            var other => throw new ArgumentException($"Field '{other}' is not supported. Use 'slidenum' or 'datetime'."),
        };
        // Deterministic ids keep output stable between runs. (No crypto: MD5 is unavailable in browser-wasm.)
        var id = new Guid(0x50574644, 0x4649, 0x454C, BitConverter.GetBytes((long)fieldCount++));
        var text = run.Text.Length > 0 ? run.Text : type == "slidenum" ? "‹#›" : string.Empty;
        return new A.Field(RunProperties<A.RunProperties>(run.Props), new A.Text(text)) { Id = id.ToString("B").ToUpperInvariant(), Type = type };
    }

    private static T? Spacing<T>(M.Spacing? spacing) where T : DocumentFormat.OpenXml.OpenXmlCompositeElement, new()
    {
        if (spacing is null || spacing.ValueCase == M.Spacing.ValueOneofCase.None)
        {
            return null;
        }
        var element = new T();
        element.AppendChild<DocumentFormat.OpenXml.OpenXmlElement>(spacing.ValueCase == M.Spacing.ValueOneofCase.Percent
            ? new A.SpacingPercent { Val = Math.Clamp(spacing.Percent, 0, 13_200_000) }
            : new A.SpacingPoints { Val = Math.Clamp(spacing.Points, 0, 158_400) });
        return element;
    }

    private T RunProperties<T>(M.RunProps? props) where T : A.TextCharacterPropertiesType, new()
    {
        var result = new T { Language = "en-US", Dirty = false };
        if (props is null)
        {
            return result;
        }
        if (props.HasSize) result.FontSize = Math.Clamp(props.Size, 100, 400_000);
        if (props.HasBold) result.Bold = props.Bold;
        if (props.HasItalic) result.Italic = props.Italic;
        if (props.Underline.Length > 0) result.Underline = Enums.Check(new A.TextUnderlineValues(props.Underline), "underline");
        if (props.Strike.Length > 0) result.Strike = Enums.Check(new A.TextStrikeValues(props.Strike), "strike");
        if (props.HasBaseline) result.Baseline = Math.Clamp(props.Baseline, -100_000, 100_000);
        if (props.HasSpacing) result.Spacing = Math.Clamp(props.Spacing, -400_000, 400_000);
        if (props.Caps.Length > 0) result.Capital = Enums.Check(new A.TextCapsValues(props.Caps), "caps");

        // CT_TextCharacterProperties child order: fill, highlight, latin, ea, cs, hlinkClick.
        if (props.Color is not null) result.AppendChild(new A.SolidFill(DrawingMapper.Color(props.Color)));
        if (props.Highlight is not null) result.AppendChild(new A.Highlight(DrawingMapper.Color(props.Highlight)));
        if (props.HasLatinFont) result.AppendChild(new A.LatinFont { Typeface = props.LatinFont });
        if (props.HasEastAsianFont) result.AppendChild(new A.EastAsianFont { Typeface = props.EastAsianFont });
        if (props.HasComplexFont) result.AppendChild(new A.ComplexScriptFont { Typeface = props.ComplexFont });
        if (props.Link is { Url.Length: > 0 } link && result is A.RunProperties)
        {
            var hlink = new A.HyperlinkOnClick { Id = hyperlinkRelationship(ParseUrl(link.Url)) };
            if (link.Tooltip.Length > 0) hlink.Tooltip = link.Tooltip;
            result.AppendChild(hlink);
        }
        return result;
    }

    private static Uri ParseUrl(string url)
    {
        if (!Uri.TryCreate(url, UriKind.Absolute, out var uri) || uri.Scheme is not ("http" or "https" or "mailto"))
        {
            throw new ArgumentException($"Hyperlink '{url}' must be an absolute http, https or mailto URL.");
        }
        return uri;
    }

    private static int Emu32(long emu) => (int)Math.Clamp(emu, 0, 51_206_400);
}
