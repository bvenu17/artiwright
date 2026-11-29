using System.IO.Compression;
using Artiwright.Engine.Common;
using Artiwright.Engine.Pptx.Read;

namespace Artiwright.Engine.Tests;

/// <summary>Files from outside are refused before reading when they would unzip to far more than they are.</summary>
public class PackageLimitsTests
{
    private static byte[] Zip(Action<ZipArchive> fill)
    {
        using var output = new MemoryStream();
        using (var zip = new ZipArchive(output, ZipArchiveMode.Create, leaveOpen: true)) fill(zip);
        return output.ToArray();
    }

    [Fact]
    public void RefusesAZipBomb()
    {
        // 100 MB of zeros zip to about 100 KB, a ratio no Office part has.
        var bomb = Zip(zip =>
        {
            using var s = zip.CreateEntry("ppt/slides/slide1.xml", CompressionLevel.Optimal).Open();
            var zeros = new byte[1024 * 1024];
            for (var i = 0; i < 100; i++) s.Write(zeros);
        });
        Assert.True(bomb.Length < 1024 * 1024);
        var error = Assert.Throws<ArgumentException>(() => PptxReader.Read(bomb));
        Assert.Contains("not opened", error.Message);
    }

    [Fact]
    public void RefusesTooManyParts()
    {
        var many = Zip(zip =>
        {
            for (var i = 0; i <= Packages.MaxEntries; i++) zip.CreateEntry($"p/{i}.xml", CompressionLevel.Fastest);
        });
        var error = Assert.Throws<ArgumentException>(() => Packages.CheckLimits(many));
        Assert.Contains("parts", error.Message);
    }

    [Fact]
    public void OpensOrdinaryFiles()
    {
        // The seed corpus has decks with video and audio; none comes near the limits.
        var dir = new DirectoryInfo(AppContext.BaseDirectory);
        while (dir is not null && !Directory.Exists(Path.Combine(dir.FullName, "corpus", "seed"))) dir = dir.Parent;
        Assert.NotNull(dir);
        var files = Directory.GetFiles(Path.Combine(dir.FullName, "corpus"), "*.*", SearchOption.AllDirectories)
            .Where(f => f.EndsWith(".pptx") || f.EndsWith(".xlsx") || f.EndsWith(".potx")).ToList();
        Assert.NotEmpty(files);
        foreach (var file in files) Packages.CheckLimits(File.ReadAllBytes(file));
    }
}
