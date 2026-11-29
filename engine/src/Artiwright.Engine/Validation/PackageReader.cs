using System.Globalization;
using System.Text.RegularExpressions;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using A = DocumentFormat.OpenXml.Drawing;
using A16 = DocumentFormat.OpenXml.Office2016.Drawing;
using C = DocumentFormat.OpenXml.Drawing.Charts;
using P = DocumentFormat.OpenXml.Presentation;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace Artiwright.Engine.Validation;

public sealed record SlideSummary(
    int Index,
    IReadOnlyList<string> CreationIds,
    IReadOnlyList<uint> DuplicateShapeIds,
    int Charts,
    int Tables,
    int Pictures);

public sealed record ChartSummary(int Slide, string? CreationId, bool HasWorkbook, int CheckedRefs, IReadOnlyList<string> Mismatches);

public sealed record PackageProblem(string Code, string? Part, string Message);

/// <summary>
/// A link out of the package: a linked resource Office loads when the file opens (a picture,
/// object, media or template; Kind "resource"), or a hyperlink to something other than a web page
/// or e-mail address (a local file, network share or other scheme; Kind "hyperlink").
/// </summary>
public sealed record ExternalLink(string Part, string Kind, string Type, string Target);

/// <summary>What a written .pptx holds, read back with the Open XML SDK: the finalizer's re-import.</summary>
public sealed record PackageSummary(
    bool Readable,
    int SlideCount,
    IReadOnlyList<SlideSummary> Slides,
    IReadOnlyList<ChartSummary> Charts,
    IReadOnlyList<PackageProblem> Problems,
    IReadOnlyList<ExternalLink> ExternalLinks);

/// <summary>
/// Re-opens a presentation and reports its structure: slides in order with the creation ids of their
/// objects, duplicate shape ids, parts without a content type, charts without their parts, and chart
/// caches that differ from the embedded workbook. Messages carry cell addresses and values, never text.
/// </summary>
public static partial class PackageReader
{
    public static PackageSummary Summarize(byte[] file)
    {
        Common.Packages.CheckLimits(file);
        PresentationDocument doc;
        try
        {
            doc = PresentationDocument.Open(new MemoryStream(file, writable: false), false);
        }
        catch (Exception ex) when (ex is not OutOfMemoryException)
        {
            return new PackageSummary(false, 0, [], [], [new PackageProblem("package/unreadable", null, ex.GetType().Name)], []);
        }

        using (doc)
        {
            var problems = new List<PackageProblem>();
            foreach (var part in doc.GetAllParts())
            {
                if (string.IsNullOrEmpty(part.ContentType))
                {
                    problems.Add(new PackageProblem("package/missing-content-type", part.Uri.ToString(), "Part has no content type."));
                }
            }

            var presentation = doc.PresentationPart;
            var slides = new List<SlideSummary>();
            var charts = new List<ChartSummary>();
            var ids = presentation?.Presentation?.SlideIdList?.Elements<P.SlideId>().ToList() ?? [];
            for (var i = 0; i < ids.Count; i++)
            {
                var rid = ids[i].RelationshipId?.Value;
                if (rid is null || presentation!.GetPartById(rid) is not SlidePart slidePart)
                {
                    problems.Add(new PackageProblem("package/missing-slide", null, $"Slide {i + 1} has no slide part."));
                    continue;
                }
                var tree = slidePart.Slide?.CommonSlideData?.ShapeTree;
                // mc:Fallback repeats an object for older readers (an Office 2016 chart's picture),
                // with the same shape id: count what PowerPoint shows, the mc:Choice.
                var creation = tree?.Descendants<A16.CreationId>()
                    .Where(Shown)
                    .Select(c => (c.Id?.Value ?? "").Trim('{', '}').ToLowerInvariant())
                    .Where(c => c.Length > 0)
                    .ToList() ?? [];
                var shapeIds = tree?.Descendants<P.NonVisualDrawingProperties>().Where(Shown).Select(n => n.Id?.Value ?? 0U).ToList() ?? [];
                var duplicates = shapeIds.GroupBy(v => v).Where(g => g.Count() > 1).Select(g => g.Key).ToList();
                foreach (var d in duplicates)
                {
                    problems.Add(new PackageProblem("package/duplicate-shape-id", slidePart.Uri.ToString(), $"Shape id {d} is used more than once."));
                }

                var frames = tree?.Descendants<P.GraphicFrame>().Where(Shown).ToList() ?? [];
                var chartCount = 0;
                foreach (var frame in frames)
                {
                    var reference = frame.Descendants<C.ChartReference>().FirstOrDefault();
                    if (reference is null)
                    {
                        // An Office 2016 chart (chartex): a graphic frame pointing at a chartex part.
                        var chartEx = frame.Descendants<A.GraphicData>().FirstOrDefault(g => g.Uri?.Value == Charts.ChartExWriter.GraphicDataUri);
                        if (chartEx?.FirstChild is { } exRef)
                        {
                            chartCount++;
                            var exId = frame.Descendants<A16.CreationId>().FirstOrDefault()?.Id?.Value?.Trim('{', '}').ToLowerInvariant();
                            var exRid = exRef.GetAttribute("id", RelationshipsNs).Value;
                            var exPart = exRid is not null && slidePart.TryGetPartById(exRid, out var exFound) ? exFound as ExtendedChartPart : null;
                            if (exPart is null)
                            {
                                problems.Add(new PackageProblem("package/chart-missing-part", slidePart.Uri.ToString(), $"A chart on slide {i + 1} has no chart part."));
                            }
                            charts.Add(new ChartSummary(i + 1, exId, exPart?.EmbeddedPackagePart is not null, 0, []));
                        }
                        continue;
                    }
                    chartCount++;
                    var frameId = frame.Descendants<A16.CreationId>().FirstOrDefault()?.Id?.Value?.Trim('{', '}').ToLowerInvariant();
                    var chartRid = reference.Id?.Value;
                    if (chartRid is null || !slidePart.TryGetPartById(chartRid, out var found) || found is not ChartPart chartPart)
                    {
                        problems.Add(new PackageProblem("package/chart-missing-part", slidePart.Uri.ToString(), $"A chart on slide {i + 1} has no chart part."));
                        charts.Add(new ChartSummary(i + 1, frameId, false, 0, []));
                        continue;
                    }
                    charts.Add(CheckChart(i + 1, frameId, chartPart, problems));
                }

                slides.Add(new SlideSummary(
                    i + 1,
                    creation,
                    duplicates,
                    chartCount,
                    frames.Count(f => f.Descendants<A.Table>().Any()),
                    tree?.Descendants<P.Picture>().Count(Shown) ?? 0));
            }
            return new PackageSummary(true, ids.Count, slides, charts, problems, ExternalLinks(doc));
        }
    }

    /// <summary>Every external relationship worth a warning, in every part and the package itself.</summary>
    internal static List<ExternalLink> ExternalLinks(OpenXmlPackage doc)
    {
        var links = new List<ExternalLink>();
        void Collect(string part, OpenXmlPartContainer container)
        {
            foreach (var rel in container.ExternalRelationships)
            {
                links.Add(new ExternalLink(part, "resource", ShortType(rel.RelationshipType), rel.Uri.OriginalString));
            }
            foreach (var link in container.HyperlinkRelationships.Where(h => h.IsExternal && !WebOrMail(h.Uri)))
            {
                links.Add(new ExternalLink(part, "hyperlink", "hyperlink", link.Uri.OriginalString));
            }
        }
        Collect("/", doc);
        foreach (var part in doc.GetAllParts()) Collect(part.Uri.ToString(), part);
        return links;
    }

    private static bool WebOrMail(Uri uri) =>
        uri.IsAbsoluteUri && uri.Scheme is "http" or "https" or "mailto";

    private static string ShortType(string type) => type[(type.LastIndexOf('/') + 1)..];

    private const string RelationshipsNs = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

    /// <summary>Not inside an mc:Fallback.</summary>
    private static bool Shown(OpenXmlElement element) => !element.Ancestors<AlternateContentFallback>().Any();

    private static ChartSummary CheckChart(int slide, string? creationId, ChartPart part, List<PackageProblem> problems)
    {
        var embedded = part.EmbeddedPackagePart;
        if (embedded is null)
        {
            problems.Add(new PackageProblem("package/chart-missing-workbook", part.Uri.ToString(), $"A chart on slide {slide} has no embedded workbook."));
            return new ChartSummary(slide, creationId, false, 0, []);
        }
        Dictionary<string, string> cells;
        try
        {
            cells = ReadCells(embedded);
        }
        catch (Exception ex) when (ex is not OutOfMemoryException)
        {
            problems.Add(new PackageProblem("package/chart-unreadable-workbook", embedded.Uri.ToString(), ex.GetType().Name));
            return new ChartSummary(slide, creationId, true, 0, []);
        }

        var mismatches = new List<string>();
        var checkedRefs = 0;
        var space = part.ChartSpace;
        if (space is null)
        {
            problems.Add(new PackageProblem("package/chart-unreadable", part.Uri.ToString(), "Chart part has no chart space."));
            return new ChartSummary(slide, creationId, true, 0, []);
        }
        foreach (var numRef in space.Descendants<C.NumberReference>())
        {
            var points = numRef.NumberingCache?.Elements<C.NumericPoint>()
                .ToDictionary(p => (int)(p.Index?.Value ?? 0), p => p.NumericValue?.Text) ?? [];
            Compare(numRef.Formula?.Text, points, cells, mismatches);
            checkedRefs++;
        }
        foreach (var strRef in space.Descendants<C.StringReference>())
        {
            var points = strRef.StringCache?.Elements<C.StringPoint>()
                .ToDictionary(p => (int)(p.Index?.Value ?? 0), p => p.NumericValue?.Text) ?? [];
            Compare(strRef.Formula?.Text, points, cells, mismatches);
            checkedRefs++;
        }
        if (mismatches.Count > 0)
        {
            problems.Add(new PackageProblem("chart/cache-mismatch", part.Uri.ToString(), $"{mismatches.Count} cached value(s) differ from the embedded workbook on slide {slide}."));
        }
        return new ChartSummary(slide, creationId, true, checkedRefs, mismatches.Take(20).ToList());
    }

    private static void Compare(string? formula, Dictionary<int, string?> points, Dictionary<string, string> cells, List<string> mismatches)
    {
        var addresses = Expand(formula);
        if (addresses is null)
        {
            mismatches.Add($"unreadable reference {formula}");
            return;
        }
        for (var i = 0; i < addresses.Count; i++)
        {
            cells.TryGetValue(addresses[i], out var cell);
            points.TryGetValue(i, out var cached);
            if (!SameValue(cell, cached))
            {
                mismatches.Add($"{addresses[i]}: cache {cached ?? "(blank)"}, cell {cell ?? "(blank)"}");
            }
        }
    }

    private static bool SameValue(string? a, string? b)
    {
        if (a == b)
        {
            return true;
        }
        return double.TryParse(a, NumberStyles.Float, CultureInfo.InvariantCulture, out var x)
            && double.TryParse(b, NumberStyles.Float, CultureInfo.InvariantCulture, out var y)
            && x.Equals(y);
    }

    /// <summary>Cell address → text or number (invariant) from the workbook's first sheet.</summary>
    private static Dictionary<string, string> ReadCells(EmbeddedPackagePart part)
    {
        using var stream = part.GetStream();
        using var copy = new MemoryStream();
        stream.CopyTo(copy);
        using var xlsx = SpreadsheetDocument.Open(new MemoryStream(copy.ToArray()), false);
        var workbook = xlsx.WorkbookPart ?? throw new InvalidDataException("No workbook part.");
        var shared = workbook.SharedStringTablePart?.SharedStringTable?.Elements<S.SharedStringItem>().Select(s => s.InnerText).ToList() ?? [];
        var sheet = workbook.WorksheetParts.FirstOrDefault()?.Worksheet ?? throw new InvalidDataException("No worksheet.");
        var cells = new Dictionary<string, string>();
        foreach (var c in sheet.Descendants<S.Cell>())
        {
            var address = c.CellReference?.Value;
            if (address is null)
            {
                continue;
            }
            var type = c.DataType?.Value;
            string? value;
            if (type == S.CellValues.InlineString)
            {
                value = c.InlineString?.InnerText;
            }
            else if (type == S.CellValues.SharedString && int.TryParse(c.CellValue?.Text, out var index) && index < shared.Count)
            {
                value = shared[index];
            }
            else
            {
                value = c.CellValue?.Text;
            }
            if (value is not null)
            {
                cells[address] = value;
            }
        }
        return cells;
    }

    [GeneratedRegex(@"^'?Sheet1'?!\$([A-Z]+)\$(\d+)(?::\$([A-Z]+)\$(\d+))?$")]
    private static partial Regex RangePattern();

    private static List<string>? Expand(string? formula)
    {
        var m = RangePattern().Match(formula ?? "");
        if (!m.Success || (m.Groups[3].Success && m.Groups[3].Value != m.Groups[1].Value))
        {
            return null;
        }
        var col = m.Groups[1].Value;
        var first = int.Parse(m.Groups[2].Value, CultureInfo.InvariantCulture);
        var last = m.Groups[4].Success ? int.Parse(m.Groups[4].Value, CultureInfo.InvariantCulture) : first;
        return Enumerable.Range(first, last - first + 1).Select(r => $"{col}{r}").ToList();
    }
}
