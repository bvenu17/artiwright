using Google.Protobuf;
using Artiwright.Engine.Pptx.Read;
using Artiwright.Engine.Pptx.Write;
using Artiwright.Engine.Samples;
using Xunit.Abstractions;
using M = Artiwright.Model.V1;

namespace Artiwright.Engine.Tests;

public class PptxReaderTests(ITestOutputHelper output)
{
    /// <summary>What the reader adds that the writer's model never had: where things came from.</summary>
    private static void Normalize(IEnumerable<M.Element> elements)
    {
        foreach (var e in elements)
        {
            e.Source = "";
            if (e.KindCase == M.Element.KindOneofCase.Group) Normalize(e.Group.Children);
        }
    }

    /// <summary>Defaults the writer fills in, applied to the model it was given.</summary>
    private static void WriterDefaults(IEnumerable<M.Element> elements)
    {
        foreach (var e in elements)
        {
            if (!Guid.TryParse(e.CreationId, out _)) e.CreationId = "";
            if (e.KindCase == M.Element.KindOneofCase.Shape && e.Placeholder is null)
            {
                var shape = e.Shape;
                if (shape.Preset.Length == 0 && shape.Custom is null) shape.Preset = "rect";
                if (shape.Text is { Paragraphs.Count: 0 } && (shape.TextBox || shape.Text.Body is not null)) shape.Text.Paragraphs.Add(new M.Paragraph());
                // Shrink without a stored scale is read as what PowerPoint shows: 100%.
                if (shape.Text?.Body is { AutoFit: M.AutoFit.ShrinkText, HasFontScale: false } shrink)
                {
                    shrink.FontScale = 100_000;
                    shrink.LineSpacingReduction = 0;
                }
                if (shape.TextBox)
                {
                    shape.Fill ??= new M.Fill { None = new M.NoFill() };
                    shape.Text ??= new M.TextBody();
                    shape.Text.Body ??= new M.BodyProps();
                    if (shape.Text.Body.AutoFit == M.AutoFit.Unspecified) shape.Text.Body.AutoFit = M.AutoFit.ResizeShape;
                }
            }
            if (e.KindCase == M.Element.KindOneofCase.Table)
            {
                if (e.Table.StyleId.Length == 0) e.Table.StyleId = "{2D5ABB26-0587-4C30-8999-92F81FD0307C}";
                foreach (var cell in e.Table.Rows.SelectMany(r => r.Cells))
                {
                    cell.Text ??= new M.TextBody();
                    if (cell.Text.Paragraphs.Count == 0) cell.Text.Paragraphs.Add(new M.Paragraph());
                }
            }
            if (e.KindCase == M.Element.KindOneofCase.Group) WriterDefaults(e.Group.Children);
        }
    }

    private static readonly JsonFormatter Json = new(JsonFormatter.Settings.Default.WithFormatDefaultValues(false));

    [Fact]
    public void ReadsBackTheSampleDeckItWasWrittenFrom()
    {
        var model = SampleDeck.Build().Presentation;
        var bytes = PptxWriter.Write(new M.Document { Presentation = model }.ToByteArray());
        var read = PptxReader.ReadPresentation(bytes);

        Assert.Equal(model.Slides.Count, read.Slides.Count);
        var differences = new List<string>();
        for (var i = 0; i < model.Slides.Count; i++)
        {
            var expected = model.Slides[i].Elements.Select(e => e.Clone()).ToList();
            WriterDefaults(expected);
            var actual = read.Slides[i].Elements.Select(e => e.Clone()).ToList();
            Normalize(actual);
            foreach (var (x, y) in expected.Zip(actual)) if (x.CreationId.Length == 0) y.CreationId = "";
            Assert.Equal(expected.Count, actual.Count);
            for (var j = 0; j < expected.Count; j++)
            {
                var a = Json.Format(expected[j]);
                var b = Json.Format(actual[j]);
                if (a != b)
                {
                    var at = Enumerable.Range(0, Math.Min(a.Length, b.Length)).FirstOrDefault(k => a[k] != b[k]);
                    var from = Math.Max(0, at - 120);
                    differences.Add($"slide {i} element {j} ({expected[j].Name}):\n  wrote …{a[from..Math.Min(a.Length, at + 160)]}\n  read  …{b[from..Math.Min(b.Length, at + 160)]}");
                }
            }
        }
        foreach (var d in differences) output.WriteLine(d);
        Assert.Empty(differences);
    }

    /// <summary>Real decks kept outside the repository (PowerPoint themes): set ARTIWRIGHT_IMPORT_DECKS to a folder.</summary>
    [Fact]
    public void ReadsRealWorldDecks()
    {
        var folder = Environment.GetEnvironmentVariable("ARTIWRIGHT_IMPORT_DECKS");
        if (folder is null || !Directory.Exists(folder)) return;
        foreach (var path in Directory.GetFiles(folder, "*.pptx"))
        {
            var read = PptxReader.ReadPresentation(File.ReadAllBytes(path));
            var kinds = read.Slides.SelectMany(s => s.Elements).GroupBy(e => e.SourceKind.Length > 0 ? e.SourceKind : e.KindCase.ToString())
                .Select(g => $"{g.Key}={g.Count()}");
            output.WriteLine($"{Path.GetFileName(path)}: {read.Slides.Count} slides, {read.Layouts.Count} layouts, {read.Images.Count} images; {string.Join(" ", kinds)}");
            Assert.NotNull(read.Master);
        }
    }
}
