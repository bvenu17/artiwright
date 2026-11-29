using System.IO.Compression;
using Google.Protobuf;
using Artiwright.Engine.Pptx.Read;
using Artiwright.Engine.Pptx.Update;
using Artiwright.Engine.Xlsx.Read;
using Artiwright.Engine.Xlsx.Update;
using Xunit.Abstractions;
using M = Artiwright.Model.V1;

namespace Artiwright.Engine.Tests;

/// <summary>
/// Openly licensed real-world files kept in the repository (corpus/seed, see corpus/LICENSES.md):
/// each one is read, and saving it unedited gives back the same file.
/// </summary>
public class SeedCorpusTests(ITestOutputHelper output)
{
    private static string Seed()
    {
        var dir = new DirectoryInfo(AppContext.BaseDirectory);
        while (dir is not null && !Directory.Exists(Path.Combine(dir.FullName, "corpus", "seed"))) dir = dir.Parent;
        return dir is null ? throw new DirectoryNotFoundException("corpus/seed") : Path.Combine(dir.FullName, "corpus", "seed");
    }

    public static TheoryData<string> Decks() => Files("*.pptx", "*.potx");

    public static TheoryData<string> Books() => Files("*.xlsx", "*.xltx");

    private static TheoryData<string> Files(params string[] patterns)
    {
        var data = new TheoryData<string>();
        foreach (var f in patterns.SelectMany(p => Directory.GetFiles(Seed(), p, SearchOption.AllDirectories)).Order())
            data.Add(Path.GetRelativePath(Seed(), f));
        return data;
    }

    [Theory]
    [MemberData(nameof(Decks))]
    public void ReadsAndKeepsDecks(string name)
    {
        var source = File.ReadAllBytes(Path.Combine(Seed(), name));
        var model = PptxReader.ReadPresentation(source);
        output.WriteLine($"{name}: {model.Slides.Count} slides, {model.Layouts.Count} layouts");
        Same(name, source, PptxUpdater.Update(source, new M.Document { Presentation = model }.ToByteArray()));
    }

    [Theory]
    [MemberData(nameof(Books))]
    public void ReadsAndKeepsWorkbooks(string name)
    {
        var source = File.ReadAllBytes(Path.Combine(Seed(), name));
        var model = XlsxReader.ReadWorkbook(source);
        output.WriteLine($"{name}: {model.Sheets.Count} sheets");
        Same(name, source, XlsxUpdater.Update(source, new M.Document { Workbook = model }.ToByteArray()));
    }

    /// <summary>The same file; a template comes back as a document (only its content type changes).</summary>
    private static void Same(string name, byte[] source, byte[] saved)
    {
        if (!name.EndsWith(".potx", StringComparison.Ordinal) && !name.EndsWith(".xltx", StringComparison.Ordinal))
        {
            Assert.Equal(source, saved);
            return;
        }
        Assert.Equal(["[Content_Types].xml"], Changed(source, saved));
    }

    private static List<string> Changed(byte[] a, byte[] b)
    {
        static Dictionary<string, byte[]> Entries(byte[] zip)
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
        var (x, y) = (Entries(a), Entries(b));
        return [.. x.Keys.Union(y.Keys).Where(k => !x.TryGetValue(k, out var p) || !y.TryGetValue(k, out var q) || !p.AsSpan().SequenceEqual(q)).Order()];
    }
}
