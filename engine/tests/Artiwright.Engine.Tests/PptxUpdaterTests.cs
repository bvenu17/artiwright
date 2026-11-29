using System.IO.Compression;
using Google.Protobuf;
using Artiwright.Engine.Pptx.Read;
using Artiwright.Engine.Pptx.Update;
using Artiwright.Engine.Pptx.Write;
using Artiwright.Engine.Samples;
using Artiwright.Engine.Validation;
using Xunit.Abstractions;
using M = Artiwright.Model.V1;

namespace Artiwright.Engine.Tests;

public class PptxUpdaterTests(ITestOutputHelper output)
{
    private static byte[] Sample() => PptxWriter.Write(SampleDeck.Build().ToByteArray());

    private static byte[] Update(byte[] source, M.Presentation model) =>
        PptxUpdater.Update(source, new M.Document { Presentation = model }.ToByteArray());

    private static Dictionary<string, byte[]> Entries(byte[] zip)
    {
        using var archive = new ZipArchive(new MemoryStream(zip), ZipArchiveMode.Read);
        return archive.Entries.ToDictionary(e => e.FullName, e =>
        {
            using var s = e.Open();
            using var m = new MemoryStream();
            s.CopyTo(m);
            return m.ToArray();
        });
    }

    private static List<string> Changed(byte[] before, byte[] after)
    {
        var (a, b) = (Entries(before), Entries(after));
        return [.. a.Keys.Union(b.Keys).Where(k => !a.TryGetValue(k, out var x) || !b.TryGetValue(k, out var y) || !x.AsSpan().SequenceEqual(y)).Order()];
    }

    /// <summary>No validator issues beyond those the source already had (PowerPoint writes a few of its own).</summary>
    private void Valid(byte[] file, byte[]? source = null)
    {
        static string Key(ValidationIssue i) => $"{i.Code} {i.Part} {i.Path}";
        var before = source is null ? [] : PackageValidator.Validate(source, DocumentKind.Presentation).Issues.Select(Key).ToHashSet();
        var report = PackageValidator.Validate(file, DocumentKind.Presentation);
        var added = report.Issues.Where(i => !before.Contains(Key(i))).ToList();
        foreach (var i in added) output.WriteLine($"{i.Code} {i.Part} {i.Path}: {i.Message}");
        Assert.Empty(added);
    }

    /// <summary>The model as read back, without where things came from (a new read knows new places).</summary>
    private static M.Presentation Comparable(M.Presentation p)
    {
        var x = p.Clone();
        foreach (var s in x.Slides)
        {
            s.Source = "";
            // A slide's id comes from its slide id in the file: new slides get theirs on the next read.
            s.CreationId = "";
            Strip(s.Elements);
        }
        x.Images.Clear();
        return x;
    }

    private static void Strip(IEnumerable<M.Element> elements)
    {
        foreach (var e in elements)
        {
            e.Source = "";
            if (e.KindCase == M.Element.KindOneofCase.Group) Strip(e.Group.Children);
        }
    }

    private static readonly JsonFormatter Json = new(JsonFormatter.Settings.Default.WithFormatDefaultValues(false));

    private void SameSlides(M.Presentation expected, M.Presentation actual)
    {
        var (a, b) = (Comparable(expected), Comparable(actual));
        Assert.Equal(a.Slides.Count, b.Slides.Count);
        for (var i = 0; i < a.Slides.Count; i++)
        {
            var (x, y) = (Json.Format(a.Slides[i]), Json.Format(b.Slides[i]));
            if (x == y) continue;
            var at = Enumerable.Range(0, Math.Min(x.Length, y.Length)).FirstOrDefault(k => x[k] != y[k]);
            output.WriteLine($"slide {i}:\n  model …{x[Math.Max(0, at - 150)..Math.Min(x.Length, at + 150)]}\n  read  …{y[Math.Max(0, at - 150)..Math.Min(y.Length, at + 150)]}");
            Assert.Fail($"slide {i} differs");
        }
    }

    [Fact]
    public void AnUneditedDeckComesBackByteForByte()
    {
        var source = Sample();
        var model = PptxReader.ReadPresentation(source);
        Assert.Empty(Changed(source, Update(source, model)));
    }

    [Fact]
    public void ChangingTextTouchesOnlyThatSlideAndKeepsFormatting()
    {
        var source = Sample();
        var model = PptxReader.ReadPresentation(source);
        var title = model.Slides[0].Elements.First(e => e.Name == "title");
        title.Shape.Text.Paragraphs[0].Runs[0].Text = "Edited title";
        var updated = Update(source, model);
        Assert.Equal(["ppt/slides/slide1.xml"], Changed(source, updated));
        Valid(updated);
        var read = PptxReader.ReadPresentation(updated);
        SameSlides(model, read);
        // The run kept its size and bold.
        var run = read.Slides[0].Elements.First(e => e.Name == "title").Shape.Text.Paragraphs[0].Runs[0];
        Assert.Equal(4800, run.Props.Size);
        Assert.True(run.Props.Bold);
    }

    [Fact]
    public void MovesRecolorsAndRestylesObjects()
    {
        var source = Sample();
        var model = PptxReader.ReadPresentation(source);
        var card = model.Slides[1].Elements.First(e => e.Name == "card");
        card.Frame.X += 952_500;
        card.Frame.Width -= 190_500;
        card.Shape.Fill = new M.Fill { Solid = new M.SolidFill { Color = new M.Color { Rgb = "0A7652" } } };
        card.Shape.Line = new M.Line { Width = 19_050, Fill = new M.Fill { Solid = new M.SolidFill { Color = new M.Color { Theme = M.ThemeColor.Accent2 } } } };
        card.Shape.Preset = "ellipse";
        card.Shape.Adjust.Clear();
        var updated = Update(source, model);
        Valid(updated);
        SameSlides(model, PptxReader.ReadPresentation(updated));
    }

    [Fact]
    public void AddsRemovesDuplicatesAndReordersSlides()
    {
        var source = Sample();
        var model = PptxReader.ReadPresentation(source);
        // Duplicate slide 2 (new ids for the copy and its objects), drop slide 4, move the last first.
        var copy = model.Slides[1].Clone();
        copy.CreationId = Guid.NewGuid().ToString();
        foreach (var e in copy.Elements) e.CreationId = Guid.NewGuid().ToString();
        copy.Elements.First(e => e.Name == "heading").Shape.Text.Paragraphs[0].Runs[0].Text = "The copy";
        model.Slides.Insert(2, copy);
        model.Slides.RemoveAt(4);
        var last = model.Slides[^1];
        model.Slides.RemoveAt(model.Slides.Count - 1);
        model.Slides.Insert(0, last);
        // A new slide with a text box.
        model.Slides.Add(new M.Slide
        {
            CreationId = Guid.NewGuid().ToString(),
            LayoutId = model.Layouts[0].CreationId,
            Elements =
            {
                new M.Element
                {
                    CreationId = Guid.NewGuid().ToString(),
                    Name = "added",
                    Frame = new M.Rect { X = 685_800, Y = 685_800, Width = 6_096_000, Height = 914_400 },
                    Shape = new M.Shape
                    {
                        Preset = "rect",
                        TextBox = true,
                        Fill = new M.Fill { None = new M.NoFill() },
                        Text = new M.TextBody
                        {
                            Body = new M.BodyProps { AutoFit = M.AutoFit.ResizeShape },
                            Paragraphs = { new M.Paragraph { Runs = { new M.Run { Text = "A new slide", Props = new M.RunProps { Size = 3200 } } } } },
                        },
                    },
                },
            },
            Notes = new M.TextBody { Paragraphs = { new M.Paragraph { Runs = { new M.Run { Text = "Notes on the new slide" } } } } },
        });
        var updated = Update(source, model);
        Valid(updated);
        var read = PptxReader.ReadPresentation(updated);
        SameSlides(model, read);
    }

    [Fact]
    public void EditsTableCellsAndNotes()
    {
        var source = Sample();
        var model = PptxReader.ReadPresentation(source);
        var slide = model.Slides.First(s => s.Elements.Any(e => e.KindCase == M.Element.KindOneofCase.Table));
        var table = slide.Elements.First(e => e.KindCase == M.Element.KindOneofCase.Table).Table;
        table.Rows[1].Cells[1].Text.Paragraphs[0].Runs[0].Text = "$99M";
        table.Rows[2].Cells[0].Fill = new M.Fill { Solid = new M.SolidFill { Color = new M.Color { Rgb = "FFF3D1" } } };
        slide.Notes = new M.TextBody { Paragraphs = { new M.Paragraph { Runs = { new M.Run { Text = "Updated notes" } } } } };
        var updated = Update(source, model);
        Valid(updated);
        SameSlides(model, PptxReader.ReadPresentation(updated));
    }

    [Fact]
    public void AddsNotesToASlideWithout()
    {
        var source = Sample();
        var model = PptxReader.ReadPresentation(source);
        var slide = model.Slides.First(s => s.Notes is null);
        slide.Notes = new M.TextBody { Paragraphs = { new M.Paragraph { Runs = { new M.Run { Text = "New notes" } } } } };
        var updated = Update(source, model);
        Valid(updated);
        SameSlides(model, PptxReader.ReadPresentation(updated));
    }

    /// <summary>Real decks kept outside the repository (PowerPoint themes): set ARTIWRIGHT_IMPORT_DECKS to a folder.</summary>
    [Fact]
    public void RealDecksSurviveAnUneditedRoundTripAndEdits()
    {
        var folder = Environment.GetEnvironmentVariable("ARTIWRIGHT_IMPORT_DECKS");
        if (folder is null || !Directory.Exists(folder)) return;
        foreach (var path in Directory.GetFiles(folder, "*.pptx"))
        {
            var source = File.ReadAllBytes(path);
            var model = PptxReader.ReadPresentation(source);
            Assert.Empty(Changed(source, Update(source, model)));

            // Edit every text run on the first slide, move the last slide first, drop the second.
            foreach (var run in model.Slides[0].Elements.Where(e => e.Shape?.Text is not null).SelectMany(e => e.Shape.Text.Paragraphs).SelectMany(p => p.Runs))
            {
                run.Text = run.Text.ToUpperInvariant() + " (edited)";
            }
            var last = model.Slides[^1];
            model.Slides.RemoveAt(model.Slides.Count - 1);
            model.Slides.Insert(0, last);
            model.Slides.RemoveAt(2);
            var updated = Update(source, model);
            output.WriteLine($"{Path.GetFileName(path)}: {Changed(source, updated).Count} parts changed");
            // For checks in PowerPoint: ARTIWRIGHT_IMPORT_OUT=<folder> keeps the edited decks.
            if (Environment.GetEnvironmentVariable("ARTIWRIGHT_IMPORT_OUT") is { } outDir)
            {
                Directory.CreateDirectory(outDir);
                File.WriteAllBytes(Path.Combine(outDir, Path.GetFileName(path)), updated);
            }
            Valid(updated, source);
            SameSlides(model, PptxReader.ReadPresentation(updated));
        }
    }
}
