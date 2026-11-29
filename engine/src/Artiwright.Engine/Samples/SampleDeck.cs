using M = Artiwright.Model.V1;

namespace Artiwright.Engine.Samples;

/// <summary>A deck exercising every writer feature; used by tests, the CLI and manual Office checks.</summary>
public static class SampleDeck
{
    private const long Px = 9525;

    public static M.Document Build()
    {
        var presentation = new M.Presentation
        {
            SlideSize = new M.Size { Width = 1280 * Px, Height = 720 * Px },
            Theme = new M.Theme
            {
                Name = "Sample",
                Colors = new M.ThemeColors { Accent1 = "0F766E", Accent2 = "EA580C" },
                Fonts = new M.ThemeFonts { MajorLatin = "Georgia", MinorLatin = "Arial" },
            },
        };
        presentation.Slides.Add(TitleSlide());
        presentation.Slides.Add(ShapesSlide());
        presentation.Slides.Add(TextSlide());
        AddPictures(presentation);
        presentation.Slides.Add(TableSlide());
        return new M.Document { Id = "sample", SchemaVersion = EngineInfo.SchemaVersion, Presentation = presentation };
    }

    private static M.Slide TitleSlide()
    {
        var slide = new M.Slide { CreationId = "slide-title" };
        slide.Elements.Add(Shape("band", 0, 0, 1280, 12, new M.Shape { Preset = "rect", Fill = Solid(Theme(M.ThemeColor.Accent1)) }));
        slide.Elements.Add(TextBox("title", 72, 240, 1136, 120, Para(Run("Artiwright writer sample", 4800, bold: true))));
        slide.Elements.Add(TextBox("subtitle", 72, 370, 1136, 60,
            Para(Run("Theme, geometry, fills, lines, effects and rich text", 2000, color: Theme(M.ThemeColor.Tx2)))));
        return slide;
    }

    private static M.Slide ShapesSlide()
    {
        var slide = new M.Slide { CreationId = "slide-shapes" };
        slide.Elements.Add(TextBox("heading", 72, 40, 1136, 60, Para(Run("Geometry, fills, lines, effects", 3200, bold: true))));

        var card = new M.Shape
        {
            Preset = "roundRect",
            Adjust = { new M.AdjustValue { Name = "adj", Value = 8000 } },
            Fill = new M.Fill
            {
                Gradient = new M.GradientFill
                {
                    Stops =
                    {
                        new M.GradientStop { Position = 0, Color = Theme(M.ThemeColor.Accent1) },
                        new M.GradientStop { Position = 100_000, Color = new M.Color { Theme = M.ThemeColor.Accent1, LumMod = 60_000, LumOff = 40_000 } },
                    },
                    Linear = new M.LinearShade { Angle = 5_400_000 },
                },
            },
            Effects = new M.Effects
            {
                OuterShadow = new M.OuterShadow { Blur = 12 * Px, Distance = 4 * Px, Direction = 5_400_000, Color = new M.Color { Rgb = "000000", Alpha = 20_000 } },
            },
            Text = new M.TextBody
            {
                Body = new M.BodyProps { Anchor = M.VerticalAnchor.Middle },
                Paragraphs = { Para(M.ParagraphAlign.Center, Run("Gradient + shadow", 2200, color: new M.Color { Rgb = "FFFFFF" }, bold: true)) },
            },
        };
        slide.Elements.Add(Shape("card", 72, 130, 360, 220, card));

        var patterned = new M.Shape
        {
            Preset = "ellipse",
            Fill = new M.Fill { Pattern = new M.PatternFill { Preset = "diagCross", Foreground = Theme(M.ThemeColor.Accent2), Background = new M.Color { Rgb = "FFF7ED" } } },
            Line = new M.Line { Width = 2 * Px, Fill = Solid(Theme(M.ThemeColor.Accent2)) },
        };
        slide.Elements.Add(Shape("pattern", 480, 130, 220, 220, patterned));

        var arrow = new M.Shape { Preset = "rightArrow", Fill = Solid(new M.Color { Rgb = "334155" }) };
        slide.Elements.Add(Shape("arrow", 760, 190, 200, 100, arrow, rotation: 15 * 60_000));

        var star = new M.Shape { Preset = "star5", Fill = Solid(new M.Color { Rgb = "FACC15" }), Line = new M.Line { Width = Px, Fill = Solid(new M.Color { Rgb = "A16207" }) } };
        slide.Elements.Add(Shape("star", 1000, 150, 180, 180, star, flipH: true));

        var connector = new M.Shape
        {
            Preset = "line",
            Line = new M.Line
            {
                Width = 3 * Px,
                Fill = Solid(new M.Color { Rgb = "64748B" }),
                Dash = "dash",
                Cap = "rnd",
                Join = "round",
                Head = new M.LineEnd { Type = "oval", Width = "sm", Length = "sm" },
                Tail = new M.LineEnd { Type = "triangle", Width = "med", Length = "med" },
            },
        };
        slide.Elements.Add(Shape("dashed-arrow", 72, 420, 560, 0, connector));

        var freeform = new M.Shape
        {
            Custom = new M.CustomGeometry
            {
                Paths =
                {
                    new M.GeometryPath
                    {
                        Width = 1000, Height = 1000,
                        Commands =
                        {
                            new M.PathCommand { MoveTo = new M.Point { X = 0, Y = 1000 } },
                            new M.PathCommand { LineTo = new M.Point { X = 500, Y = 0 } },
                            new M.PathCommand { CubicTo = new M.CubicTo { Control1 = new M.Point { X = 700, Y = 300 }, Control2 = new M.Point { X = 900, Y = 700 }, End = new M.Point { X = 1000, Y = 1000 } } },
                            new M.PathCommand { Close = new M.ClosePath() },
                        },
                    },
                },
            },
            Fill = Solid(new M.Color { Theme = M.ThemeColor.Accent1, Alpha = 60_000 }),
        };
        slide.Elements.Add(Shape("freeform", 720, 400, 260, 240, freeform, description: "Custom freeform shape"));
        return slide;
    }

    private static M.Slide TextSlide()
    {
        var slide = new M.Slide { CreationId = "slide-text" };
        slide.Elements.Add(TextBox("heading", 72, 40, 1136, 60, Para(Run("Rich text", 3200, bold: true))));

        var bullets = new M.TextBody
        {
            Body = new M.BodyProps { InsetLeft = 12 * Px, InsetRight = 12 * Px, AutoFit = M.AutoFit.ShrinkText },
            Paragraphs =
            {
                Bulleted(new M.Bullet { Char = new M.CharBullet { Char = "•" } }, 0, Run("Character bullet with ", 2000), Run("bold", 2000, bold: true), Run(" and ", 2000), Run("italic", 2000, italic: true)),
                Bulleted(new M.Bullet { Char = new M.CharBullet { Char = "–" } }, 1, Run("Second level, underlined", 1800, underline: "sng")),
                Bulleted(new M.Bullet { AutoNumber = new M.AutoNumberBullet { Scheme = "arabicPeriod" } }, 0, Run("Numbered item", 2000)),
                Bulleted(new M.Bullet { AutoNumber = new M.AutoNumberBullet { Scheme = "arabicPeriod" } }, 0, Run("E = mc", 2000), Superscript("2")),
            },
        };
        slide.Elements.Add(Shape("bullets", 72, 130, 640, 300, new M.Shape { Preset = "rect", Fill = Solid(new M.Color { Rgb = "F8FAFC" }), Line = new M.Line { Width = Px, Fill = Solid(new M.Color { Rgb = "E2E8F0" }) }, Text = bullets }));

        var link = new M.Run { Text = "artiwright on GitHub", Props = new M.RunProps { Size = 2000, Link = new M.Hyperlink { Url = "https://github.com/bvenu17/artiwright", Tooltip = "Open the repository" } } };
        var highlighted = new M.Run { Text = "highlighted", Props = new M.RunProps { Size = 2000, Highlight = new M.Color { Rgb = "FEF08A" } } };
        var spaced = new M.Paragraph
        {
            Props = new M.ParagraphProps { LineSpacing = new M.Spacing { Percent = 150_000 }, SpaceAfter = new M.Spacing { Points = 1200 } },
            Runs = { Run("A link to ", 2000), link, Run(", a ", 2000), highlighted, Run(" word, a soft", 2000), new M.Run { LineBreak = true }, Run("line break and 1.5 line spacing.", 2000) },
        };
        slide.Elements.Add(TextBox("links", 760, 130, 448, 300, spaced));
        return slide;
    }

    public const string SvgIcon = """
        <svg xmlns="http://www.w3.org/2000/svg" width="96" height="96" viewBox="0 0 96 96"><circle cx="48" cy="48" r="40" fill="#0F766E"/><path d="M28 50l14 14 26-30" stroke="#fff" stroke-width="8" fill="none" stroke-linecap="round"/></svg>
        """;

    private static void AddPictures(M.Presentation presentation)
    {
        var photo = Asset(TinyPng.Gradient(160, 90, (15, 118, 110), (234, 88, 12)), "image/png", 160, 90);
        var fallback = Asset(TinyPng.Gradient(96, 96, (15, 118, 110), (15, 118, 110)), "image/png", 96, 96);
        var svg = Asset(System.Text.Encoding.UTF8.GetBytes(SvgIcon), "image/svg+xml", 96, 96);
        presentation.Images.Add(photo);
        presentation.Images.Add(fallback);
        presentation.Images.Add(svg);

        var slide = new M.Slide { CreationId = "slide-pictures" };
        slide.Elements.Add(TextBox("heading", 72, 40, 1136, 60, Para(Run("Pictures", 3200, bold: true))));
        slide.Elements.Add(Picture("photo", 72, 130, 480, 270, new M.Picture { ImageId = photo.Id }, "A teal to orange gradient"));
        slide.Elements.Add(Picture("cropped", 600, 130, 270, 270, new M.Picture
        {
            ImageId = photo.Id,
            Crop = new M.Crop { Left = 21_875, Right = 21_875 },
            Preset = "ellipse",
            Line = new M.Line { Width = 3 * Px, Fill = Solid(new M.Color { Rgb = "FFFFFF" }) },
            Effects = new M.Effects { OuterShadow = new M.OuterShadow { Blur = 10 * Px, Distance = 3 * Px, Direction = 5_400_000, Color = new M.Color { Rgb = "000000", Alpha = 25_000 } } },
        }, "Circular crop of the gradient"));
        slide.Elements.Add(Picture("icon", 920, 160, 192, 192, new M.Picture { ImageId = fallback.Id, SvgImageId = svg.Id }, "Check mark icon (SVG)"));
        presentation.Slides.Add(slide);

        // The same image on the title slide: the image part must be shared, not duplicated.
        presentation.Slides[0].Elements.Add(Picture("thumb", 1088, 560, 160, 90, new M.Picture { ImageId = photo.Id }, "Gradient thumbnail"));
    }

    public static M.ImageAsset Asset(byte[] data, string contentType, int width, int height) => new()
    {
        Id = Convert.ToHexStringLower(System.Security.Cryptography.SHA256.HashData(data)),
        ContentType = contentType,
        Data = Google.Protobuf.ByteString.CopyFrom(data),
        PixelWidth = width,
        PixelHeight = height,
    };

    private static M.Element Picture(string name, int x, int y, int w, int h, M.Picture picture, string alt) =>
        new() { CreationId = name, Name = name, Frame = Frame(x, y, w, h), Picture = picture, Description = alt };

    private static M.Slide TableSlide()
    {
        var slide = new M.Slide { CreationId = "slide-table" };
        slide.Elements.Add(TextBox("heading", 72, 40, 1136, 60, Para(Run("Tables", 3200, bold: true))));

        var border = new M.Line { Width = Px, Fill = Solid(new M.Color { Rgb = "CBD5E1" }) };
        M.TableCell Cell(string text, bool header = false, bool number = false)
        {
            var run = Run(text, 1600, bold: header, color: header ? new M.Color { Rgb = "FFFFFF" } : null);
            var cell = new M.TableCell
            {
                Text = new M.TextBody { Paragraphs = { Para(number ? M.ParagraphAlign.Right : M.ParagraphAlign.Left, run) } },
                Borders = new M.CellBorders { Left = border, Right = border, Top = border, Bottom = border },
                MarginLeft = 8 * Px, MarginRight = 8 * Px, MarginTop = 4 * Px, MarginBottom = 4 * Px,
                Anchor = M.VerticalAnchor.Middle,
            };
            if (header) cell.Fill = Solid(Theme(M.ThemeColor.Accent1));
            return cell;
        }

        var table = new M.Table { Flags = new M.TableFlags { FirstRow = true, BandRows = true } };
        table.ColumnWidths.AddRange([400 * Px, 240 * Px, 240 * Px, 256 * Px]);

        var header = new M.TableRow { Height = 40 * Px };
        var segment = Cell("Segment", header: true);
        header.Cells.Add(segment);
        var span = Cell("FY2026 ARR ($M)", header: true);
        span.GridSpan = 2;
        header.Cells.Add(span);
        header.Cells.Add(new M.TableCell { HMerge = true, Text = new M.TextBody() });
        header.Cells.Add(Cell("Change", header: true, number: true));
        table.Rows.Add(header);

        string[][] data = [["Enterprise", "42.0", "48.1", "+14.5%"], ["Mid-market", "28.4", "31.0", "+9.2%"], ["SMB", "17.3", "17.9", "+3.5%"]];
        foreach (var values in data)
        {
            var row = new M.TableRow { Height = 36 * Px };
            row.Cells.Add(Cell(values[0]));
            row.Cells.AddRange(values.Skip(1).Select(v => Cell(v, number: true)));
            table.Rows.Add(row);
        }
        // Vertical merge: the last column's two bottom cells.
        table.Rows[2].Cells[3].RowSpan = 2;
        table.Rows[3].Cells[3] = new M.TableCell { VMerge = true, Text = new M.TextBody() };

        slide.Elements.Add(new M.Element { CreationId = "arr-table", Name = "arr-table", Frame = Frame(72, 130, 1136, 148), Table = table, Description = "ARR by segment" });
        return slide;
    }

    private static M.Color Theme(M.ThemeColor color) => new() { Theme = color };

    private static M.Fill Solid(M.Color color) => new() { Solid = new M.SolidFill { Color = color } };

    private static M.Rect Frame(int x, int y, int w, int h) => new() { X = x * Px, Y = y * Px, Width = w * Px, Height = h * Px };

    private static M.Element Shape(string name, int x, int y, int w, int h, M.Shape shape, int rotation = 0, bool flipH = false, string description = "")
    {
        var element = new M.Element { CreationId = name, Name = name, Frame = Frame(x, y, w, h), Shape = shape, Description = description };
        if (rotation != 0 || flipH)
        {
            element.Transform = new M.Transform { Rotation = rotation, FlipH = flipH };
        }
        return element;
    }

    private static M.Element TextBox(string name, int x, int y, int w, int h, M.Paragraph paragraph) =>
        Shape(name, x, y, w, h, new M.Shape { TextBox = true, Text = new M.TextBody { Paragraphs = { paragraph } } });

    private static M.Paragraph Para(params M.Run[] runs) => Para(M.ParagraphAlign.Unspecified, runs);

    private static M.Paragraph Para(M.ParagraphAlign align, params M.Run[] runs)
    {
        var p = new M.Paragraph { Align = align };
        p.Runs.AddRange(runs);
        return p;
    }

    private static M.Paragraph Bulleted(M.Bullet bullet, int level, params M.Run[] runs)
    {
        var p = new M.Paragraph { Props = new M.ParagraphProps { Level = level, MarginLeft = (24 + level * 24) * Px, Indent = -18 * Px, Bullet = bullet } };
        p.Runs.AddRange(runs);
        return p;
    }

    private static M.Run Run(string text, int size, bool bold = false, bool italic = false, M.Color? color = null, string underline = "")
    {
        var props = new M.RunProps { Size = size };
        if (bold) props.Bold = true;
        if (italic) props.Italic = true;
        if (color is not null) props.Color = color;
        if (underline.Length > 0) props.Underline = underline;
        return new M.Run { Text = text, Props = props };
    }

    private static M.Run Superscript(string text) => new() { Text = text, Props = new M.RunProps { Size = 2000, Baseline = 30_000 } };
}
