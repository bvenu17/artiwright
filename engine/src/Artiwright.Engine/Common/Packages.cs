using System.IO.Compression;

namespace Artiwright.Engine.Common;

/// <summary>Helpers for whole packages (zip files).</summary>
public static class Packages
{
    /// <summary>Most parts a package may have.</summary>
    public const int MaxEntries = 20_000;

    /// <summary>Most bytes a package may hold once unzipped, and the most one part may hold.</summary>
    public const long MaxTotalBytes = 2L * 1024 * 1024 * 1024;
    public const long MaxPartBytes = 1L * 1024 * 1024 * 1024;

    /// <summary>
    /// A large part this many times smaller zipped than unzipped is a zip bomb: Office XML compresses
    /// about 10 to 30 times, never hundreds.
    /// </summary>
    private const long BombRatio = 200;
    private const long BombMinBytes = 64L * 1024 * 1024;

    /// <summary>
    /// Refuses a package that would unzip to far more than it is (a zip bomb) or holds absurdly
    /// many parts, before anything reads it. The sizes come from the zip's directory; a part that
    /// turns out bigger than its entry says is refused while it is read (see Bytes).
    /// </summary>
    public static void CheckLimits(byte[] source)
    {
        ZipArchive zip;
        try
        {
            zip = new ZipArchive(new MemoryStream(source, writable: false), ZipArchiveMode.Read);
        }
        catch (InvalidDataException)
        {
            return; // not a zip: the reader that opens it says so
        }
        using (zip)
        {
            if (zip.Entries.Count > MaxEntries)
                throw new ArgumentException($"This file has {zip.Entries.Count} parts; at most {MaxEntries} are opened.");
            long total = 0;
            foreach (var e in zip.Entries)
            {
                var bomb = e.Length > BombMinBytes && e.Length > e.CompressedLength * BombRatio;
                if (e.Length > MaxPartBytes || bomb)
                    throw new ArgumentException($"This file's part {e.FullName} unzips to {e.Length / (1024 * 1024)} MB; it is not opened.");
                total += e.Length;
                if (total > MaxTotalBytes)
                    throw new ArgumentException($"This file unzips to more than {MaxTotalBytes / (1024 * 1024 * 1024)} GB; it is not opened.");
            }
        }
    }

    /// <summary>
    /// The source when the saved package holds the same parts with the same content: saving
    /// recompresses every part, so a file another program zipped differently would otherwise come
    /// back with different bytes though nothing in it changed.
    /// </summary>
    public static byte[] KeepUnchanged(byte[] source, byte[] saved)
    {
        if (source.AsSpan().SequenceEqual(saved)) return source;
        try
        {
            using var a = new ZipArchive(new MemoryStream(source, writable: false), ZipArchiveMode.Read);
            using var b = new ZipArchive(new MemoryStream(saved, writable: false), ZipArchiveMode.Read);
            if (a.Entries.Count != b.Entries.Count) return saved;
            var before = a.Entries.ToDictionary(e => e.FullName, StringComparer.Ordinal);
            foreach (var entry in b.Entries)
            {
                if (!before.TryGetValue(entry.FullName, out var original) || original.Length != entry.Length || original.Crc32 != entry.Crc32) return saved;
                if (!Bytes(original).AsSpan().SequenceEqual(Bytes(entry))) return saved;
            }
            return source;
        }
        catch (InvalidDataException)
        {
            return saved;
        }
    }

    /// <summary>
    /// The package without relationships to parts it does not contain (a link to a deleted
    /// connections part, say): Office ignores them, the Open XML SDK refuses to open the file.
    /// Returns the source itself when there are none.
    /// </summary>
    public static byte[] WithoutDanglingRelationships(byte[] source)
    {
        // Every read, update and validation starts here, so the limits are checked once for all.
        CheckLimits(source);
        Dictionary<string, string>? fixedRels = null;
        try
        {
            using var zip = new ZipArchive(new MemoryStream(source, writable: false), ZipArchiveMode.Read);
            var names = new HashSet<string>(zip.Entries.Select(e => "/" + e.FullName), StringComparer.OrdinalIgnoreCase);
            foreach (var entry in zip.Entries.Where(e => e.FullName.EndsWith(".rels", StringComparison.OrdinalIgnoreCase)))
            {
                var xml = System.Text.Encoding.UTF8.GetString(Bytes(entry)).TrimStart('\uFEFF');
                var doc = System.Xml.Linq.XDocument.Parse(xml, System.Xml.Linq.LoadOptions.PreserveWhitespace);
                // "_rels/x.xml.rels" describes "x.xml"; targets are relative to x.xml's folder.
                var owner = "/" + entry.FullName.Replace("_rels/", "", StringComparison.Ordinal)[..^".rels".Length];
                var folder = owner[..(owner.LastIndexOf('/') + 1)];
                // Hyperlinks are never parts, even with an internal target ("#_ftn1" jumps in the file).
                var dangling = doc.Root?.Elements()
                    .Where(r => (string?)r.Attribute("TargetMode") != "External"
                        && !((string?)r.Attribute("Type") ?? "").EndsWith("/hyperlink", StringComparison.Ordinal)
                        && r.Attribute("Target") is { } t && !t.Value.StartsWith('#')
                        && !names.Contains(Resolve(folder, Uri.UnescapeDataString(t.Value))))
                    .ToList() ?? [];
                if (dangling.Count == 0) continue;
                foreach (var r in dangling) r.Remove();
                fixedRels ??= [];
                fixedRels[entry.FullName] = doc.Declaration + doc.ToString(System.Xml.Linq.SaveOptions.DisableFormatting);
            }
            if (fixedRels is null) return source;
            // Content types listed for parts that are not there go too.
            if (zip.GetEntry("[Content_Types].xml") is { } typesEntry)
            {
                var types = System.Xml.Linq.XDocument.Parse(System.Text.Encoding.UTF8.GetString(Bytes(typesEntry)).TrimStart('\uFEFF'));
                var missing = types.Root?.Elements().Where(e => e.Name.LocalName == "Override" && e.Attribute("PartName") is { } n && !names.Contains(n.Value)).ToList() ?? [];
                if (missing.Count > 0)
                {
                    foreach (var e in missing) e.Remove();
                    fixedRels["[Content_Types].xml"] = types.Declaration + types.ToString(System.Xml.Linq.SaveOptions.DisableFormatting);
                }
            }
            var output = new MemoryStream();
            using (var copy = new ZipArchive(output, ZipArchiveMode.Create, leaveOpen: true))
            {
                foreach (var entry in zip.Entries)
                {
                    var target = copy.CreateEntry(entry.FullName, CompressionLevel.Optimal);
                    using var to = target.Open();
                    if (fixedRels.TryGetValue(entry.FullName, out var rels)) to.Write(System.Text.Encoding.UTF8.GetBytes(rels));
                    else to.Write(Bytes(entry));
                }
            }
            return output.ToArray();
        }
        catch (Exception ex) when (ex is InvalidDataException or System.Xml.XmlException)
        {
            return source;
        }
    }

    /// <summary>
    /// A template (.potx, .xltx) as a document: only the main part's content type changes, the
    /// part keeps its name. Returns the source when it is not a template.
    /// </summary>
    public static byte[] AsDocument(byte[] source)
    {
        const string types = "[Content_Types].xml";
        (string Template, string Document)[] mains =
        [
            ("presentationml.template.main+xml", "presentationml.presentation.main+xml"),
            ("spreadsheetml.template.main+xml", "spreadsheetml.sheet.main+xml"),
        ];
        try
        {
            using var zip = new ZipArchive(new MemoryStream(source, writable: false), ZipArchiveMode.Read);
            var entry = zip.GetEntry(types);
            if (entry is null) return source;
            var xml = System.Text.Encoding.UTF8.GetString(Bytes(entry));
            var next = mains.Aggregate(xml, (x, m) => x.Replace(m.Template, m.Document, StringComparison.Ordinal));
            if (next == xml) return source;
            var output = new MemoryStream();
            using (var copy = new ZipArchive(output, ZipArchiveMode.Create, leaveOpen: true))
            {
                foreach (var e in zip.Entries)
                {
                    using var to = copy.CreateEntry(e.FullName, CompressionLevel.Optimal).Open();
                    to.Write(e.FullName == types ? System.Text.Encoding.UTF8.GetBytes(next) : Bytes(e));
                }
            }
            return output.ToArray();
        }
        catch (InvalidDataException)
        {
            return source;
        }
    }

    private static string Resolve(string folder, string target)
    {
        var path = target.StartsWith('/') ? target : folder + target;
        var parts = new List<string>();
        foreach (var piece in path.Split('/'))
        {
            if (piece is "" or ".") continue;
            if (piece == "..") { if (parts.Count > 0) parts.RemoveAt(parts.Count - 1); }
            else parts.Add(piece);
        }
        return "/" + string.Join('/', parts);
    }

    private static byte[] Bytes(ZipArchiveEntry entry)
    {
        using var s = entry.Open();
        using var m = new MemoryStream();
        // Never more than the entry says it holds: a zip can understate a part's size.
        var buffer = new byte[81920];
        int read;
        while ((read = s.Read(buffer, 0, buffer.Length)) > 0)
        {
            if (m.Length + read > entry.Length)
                throw new ArgumentException($"This file's part {entry.FullName} is bigger than the zip says; it is not opened.");
            m.Write(buffer, 0, read);
        }
        return m.ToArray();
    }
}
