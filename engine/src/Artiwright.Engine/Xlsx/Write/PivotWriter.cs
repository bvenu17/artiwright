using DocumentFormat.OpenXml.Packaging;
using S = DocumentFormat.OpenXml.Spreadsheet;
using M = Artiwright.Model.V1;

namespace Artiwright.Engine.Xlsx.Write;

/// <summary>
/// Pivot tables: a cache definition and its records on the workbook, a table definition on the
/// sheet that points at the cache, and the workbook's pivotCaches list. The XML comes laid out from
/// the SDK; Excel refreshes the table from its source when it opens the file.
/// </summary>
public static class PivotWriter
{
    /// <summary>Adds the sheet's pivot tables; returns the workbook entries (cache id, relationship id).</summary>
    public static List<S.PivotCache> Write(WorkbookPart workbook, WorksheetPart sheetPart, M.Worksheet sheet, ref uint nextCacheId)
    {
        var caches = new List<S.PivotCache>();
        foreach (var pivot in sheet.PivotTables)
        {
            if (pivot.TableXml.Length == 0 || pivot.CacheXml.Length == 0)
            {
                throw new ArgumentException($"Pivot table \"{pivot.Name}\" has no definition.");
            }
            var cacheId = nextCacheId++;
            // Made from the table part so it lands in xl/pivotCache/, as Excel keeps it; the workbook
            // then gets its own relationship to the same part.
            var table = sheetPart.AddNewPart<PivotTablePart>();
            var cache = table.AddNewPart<PivotTableCacheDefinitionPart>();
            workbook.AddPart(cache);
            var records = cache.AddNewPart<PivotTableCacheRecordsPart>();
            Feed(records, pivot.RecordsXml.Length > 0 ? pivot.RecordsXml : "<pivotCacheRecords xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" count=\"0\"/>");
            Feed(cache, pivot.CacheXml.Replace("{records}", cache.GetIdOfPart(records), StringComparison.Ordinal));
            Feed(table, pivot.TableXml.Replace("{cacheId}", cacheId.ToString(System.Globalization.CultureInfo.InvariantCulture), StringComparison.Ordinal));
            caches.Add(new S.PivotCache { CacheId = cacheId, Id = workbook.GetIdOfPart(cache) });
        }
        return caches;
    }

    private static void Feed(OpenXmlPart part, string xml)
    {
        using var stream = new MemoryStream(System.Text.Encoding.UTF8.GetBytes(xml));
        part.FeedData(stream);
    }

    /// <summary>Adds entries to the workbook's pivotCaches, creating it in schema order when missing.</summary>
    public static void Register(S.Workbook workbook, IReadOnlyCollection<S.PivotCache> caches)
    {
        if (caches.Count == 0) return;
        var list = workbook.GetFirstChild<S.PivotCaches>();
        if (list is null)
        {
            list = new S.PivotCaches();
            // CT_Workbook: … definedNames, calcPr, oleSize, customWorkbookViews, pivotCaches, …
            var before = workbook.ChildElements.LastOrDefault(e => e is S.Sheets or S.FunctionGroups or S.ExternalReferences or S.DefinedNames or S.CalculationProperties or S.OleSize or S.CustomWorkbookViews);
            if (before is not null) before.InsertAfterSelf(list);
            else workbook.AppendChild(list);
        }
        foreach (var c in caches) list.AppendChild(c);
    }

    /// <summary>The next free cache id in a workbook (opened files already have some).</summary>
    public static uint NextCacheId(S.Workbook? workbook) =>
        (workbook?.GetFirstChild<S.PivotCaches>()?.Elements<S.PivotCache>().Select(c => c.CacheId?.Value ?? 0).DefaultIfEmpty(0u).Max() ?? 0) + 1;
}
