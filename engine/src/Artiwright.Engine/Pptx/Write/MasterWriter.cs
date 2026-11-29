using A = DocumentFormat.OpenXml.Drawing;
using M = Artiwright.Model.V1;
using P = DocumentFormat.OpenXml.Presentation;

namespace Artiwright.Engine.Pptx.Write;

/// <summary>Writes the slide master (p:sldMaster) and the layouts that belong to it.</summary>
internal static class MasterWriter
{
    private static readonly Func<A.TextParagraphPropertiesType>[] Levels =
    [
        () => new A.Level1ParagraphProperties(), () => new A.Level2ParagraphProperties(), () => new A.Level3ParagraphProperties(),
        () => new A.Level4ParagraphProperties(), () => new A.Level5ParagraphProperties(), () => new A.Level6ParagraphProperties(),
        () => new A.Level7ParagraphProperties(), () => new A.Level8ParagraphProperties(), () => new A.Level9ParagraphProperties(),
    ];

    public static P.SlideMaster Master(M.Master? master, P.SlideLayoutIdList layoutIds, PartWriter writer)
    {
        var data = writer.CommonSlideData(master?.Elements ?? [], master?.Background);
        if (data.Background is null)
        {
            // Default: the theme's first background style filled with bg1.
            data.InsertAt(new P.Background(new P.BackgroundStyleReference(new A.SchemeColor { Val = A.SchemeColorValues.Background1 }) { Index = 1001U }), 0);
        }

        return new P.SlideMaster(
            data,
            new P.ColorMap
            {
                // The standard mapping unless the master sets one (dark themes: bg1 = dk1, tx1 = lt1, …).
                Background1 = Slot(master?.ColorMap?.Bg1, A.ColorSchemeIndexValues.Light1),
                Text1 = Slot(master?.ColorMap?.Tx1, A.ColorSchemeIndexValues.Dark1),
                Background2 = Slot(master?.ColorMap?.Bg2, A.ColorSchemeIndexValues.Light2),
                Text2 = Slot(master?.ColorMap?.Tx2, A.ColorSchemeIndexValues.Dark2),
                Accent1 = A.ColorSchemeIndexValues.Accent1, Accent2 = A.ColorSchemeIndexValues.Accent2,
                Accent3 = A.ColorSchemeIndexValues.Accent3, Accent4 = A.ColorSchemeIndexValues.Accent4,
                Accent5 = A.ColorSchemeIndexValues.Accent5, Accent6 = A.ColorSchemeIndexValues.Accent6,
                Hyperlink = A.ColorSchemeIndexValues.Hyperlink, FollowedHyperlink = A.ColorSchemeIndexValues.FollowedHyperlink,
            },
            layoutIds,
            TextStyles(master?.TextStyles, writer.Text));
    }

    private static A.ColorSchemeIndexValues Slot(string? name, A.ColorSchemeIndexValues fallback) => name switch
    {
        "dk1" => A.ColorSchemeIndexValues.Dark1,
        "lt1" => A.ColorSchemeIndexValues.Light1,
        "dk2" => A.ColorSchemeIndexValues.Dark2,
        "lt2" => A.ColorSchemeIndexValues.Light2,
        null or "" => fallback,
        _ => throw new ArgumentException($"Unknown color map slot \"{name}\"; use dk1, lt1, dk2 or lt2."),
    };

    private static P.TextStyles TextStyles(M.MasterTextStyles? styles, TextBodyWriter text)
    {
        if (styles is null)
        {
            return new P.TextStyles(Templates.DefaultTextStyles);
        }
        var title = new P.TitleStyle(text.LevelStyle(new A.Level1ParagraphProperties(), styles.Title ?? new M.LevelStyle()));
        var body = new P.BodyStyle();
        for (var i = 0; i < Math.Min(9, styles.Body.Count); i++)
        {
            body.AppendChild(text.LevelStyle(Levels[i](), styles.Body[i]));
        }
        var other = new P.OtherStyle(text.LevelStyle(new A.Level1ParagraphProperties(), styles.Other ?? new M.LevelStyle()));
        return new P.TextStyles(title, body, other);
    }

    public static P.SlideLayout Layout(M.Layout layout, PartWriter writer)
    {
        var type = string.IsNullOrEmpty(layout.Type) ? "blank" : layout.Type;
        return new P.SlideLayout(
            writer.CommonSlideData(layout.Elements, layout.Background, string.IsNullOrEmpty(layout.Name) ? "Layout" : layout.Name),
            new P.ColorMapOverride(new A.MasterColorMapping()))
        {
            Type = Common.Enums.Check(new P.SlideLayoutValues(type), "slide layout type"),
            Preserve = true,
        };
    }
}
