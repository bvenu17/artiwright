using Artiwright.Engine.Common;
using System.Globalization;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using Google.Protobuf;
using Artiwright.Engine.Pptx.Read;
using Artiwright.Engine.Xlsx.Read;
using Artiwright.Engine.Xlsx.Write;
using Artiwright.Engine.Pptx.Write;
using A = DocumentFormat.OpenXml.Drawing;
using M = Artiwright.Model.V1;
using S = DocumentFormat.OpenXml.Spreadsheet;
using Xdr = DocumentFormat.OpenXml.Drawing.Spreadsheet;

namespace Artiwright.Engine.Xlsx.Update;

/// <summary>
/// Saves an edited workbook model back into the package it was read from. Cells are compared by
/// content (value, formula, look), so cells that did not change keep their XML, styles and shared
/// formulas; changed cells are rewritten with the file's own cell formats where one matches.
/// Sheet sections (widths, merges, panes, rules, validation, links, notes, tables) are rewritten
/// only when they changed; sheets can be added, removed, renamed and reordered. Pivot tables,
/// macros-free extras and anything else the model does not cover stay as they were. Excel
/// recalculates on open.
/// </summary>
public static class XlsxUpdater
{
    /// <summary>
    /// Numbers this close are the same value: a recalculation in another order drifts in the last
    /// digits (a long amortization ends ~1e-12 apart), and Excel shows 15 significant digits.
    /// </summary>
    private const double Tolerance = 1e-10;

    public static byte[] Update(byte[] source, byte[] documentProto)
    {
        // A file with links to parts it lacks is updated without them; unedited, it comes back as it was.
        var asGiven = source;
        source = Packages.WithoutDanglingRelationships(source);
        var document = M.Document.Parser.ParseFrom(documentProto);
        if (document.BodyCase != M.Document.BodyOneofCase.Workbook)
        {
            throw new ArgumentException("Document does not contain a workbook.", nameof(documentProto));
        }
        var original = XlsxReader.ReadWorkbook(source);
        // What the update needs to know is read from a read-only copy: parts loaded from the editable
        // package are saved again, and only the ones that change should be.
        List<string> strings;
        string bodyFont;
        var tableIds = new TableIds();
        using (var readOnly = XlsxReader.Open(new MemoryStream(source, writable: false)))
        {
            var wb = readOnly.WorkbookPart;
            strings = (wb?.SharedStringTablePart?.SharedStringTable?.Elements<S.SharedStringItem>() ?? [])
                .Select(i => i.Text?.Text ?? string.Concat(i.Descendants<S.Text>().Select(t => t.Text))).ToList();
            bodyFont = ThemeInfo.Read(wb?.ThemePart).Model.Fonts?.MinorLatin is { Length: > 0 } body ? body : "Calibri";
            foreach (var table in wb?.WorksheetParts.SelectMany(p => p.TableDefinitionParts) ?? [])
            {
                if (table.Table is { } t) tableIds.Taken(t.Name?.Value ?? "", t.Id?.Value ?? 0);
            }
        }
        var stream = new MemoryStream();
        stream.Write(source);
        stream.Position = 0;
        using (var doc = Open(stream))
        {
            Update(doc, original, strings, bodyFont, tableIds, document.Workbook);
        }
        // A template (.potx, .xltx) is saved as a document.
        var result = Packages.KeepUnchanged(source, stream.ToArray());
        return Packages.AsDocument(ReferenceEquals(result, source) ? asGiven : result);
    }

    private static SpreadsheetDocument Open(Stream stream)
    {
        try
        {
            var doc = SpreadsheetDocument.Open(stream, true, new OpenSettings { AutoSave = true });
            return doc;
        }
        catch (Exception ex) when (ex is OpenXmlPackageException or InvalidDataException)
        {
            throw new ArgumentException($"The source file is not a workbook that can be updated: {ex.Message}", ex);
        }
    }

    private sealed class Context
    {
        public required WorkbookPart Workbook { get; init; }
        /// <summary>Pivot caches of new pivot tables, added to the workbook at the end.</summary>
        public List<S.PivotCache> Pivots { get; } = [];
        /// <summary>Found when the first pivot table is added: reading the workbook part would save it again.</summary>
        public uint? NextCacheId;

        public void AddPivots(WorksheetPart part, M.Worksheet sheet)
        {
            if (sheet.PivotTables.Count == 0) return;
            var next = NextCacheId ?? PivotWriter.NextCacheId(Workbook.Workbook);
            Pivots.AddRange(PivotWriter.Write(Workbook, part, sheet, ref next));
            NextCacheId = next;
        }
        public required M.Workbook Model { get; init; }
        public required M.Workbook Original { get; init; }
        public required StyleAppender Styles { get; init; }
        public required StringAppender Strings { get; init; }
        public required Dictionary<string, M.ImageAsset> Images { get; init; }
        public required TableIds TableIds { get; init; }
        public bool Recalculate { get; set; }
        public bool DynamicArrays { get; set; }
    }

    private static void Update(SpreadsheetDocument doc, M.Workbook original, List<string> strings, string bodyFont, TableIds tableIds, M.Workbook model)
    {
        var workbookPart = doc.WorkbookPart ?? throw new ArgumentException("The source has no workbook part.");
        // A theme chosen after opening (workbook.theme.use) replaces the file's; an unchanged one keeps its XML.
        if (model.Theme is not null && !model.Theme.Equals(original.Theme))
        {
            var themePart = workbookPart.ThemePart ?? workbookPart.AddNewPart<ThemePart>();
            themePart.Theme = new A.Theme(Templates.Theme(ThemeValues.From(model.Theme)));
        }
        var ctx = new Context
        {
            Workbook = workbookPart,
            Model = model,
            Original = original,
            Styles = new StyleAppender(workbookPart, original.Styles, bodyFont),
            Strings = new StringAppender(workbookPart, strings),
            Images = model.Images.DistinctBy(i => i.Id).ToDictionary(i => i.Id),
            TableIds = tableIds,
        };

        var bySource = original.Sheets.Where(s => s.Source.Length > 0).ToDictionary(s => s.Source);
        foreach (var sheet in model.Sheets)
        {
            if (sheet.Source.Length > 0 && bySource.TryGetValue(sheet.Source, out var before) && FindPart(workbookPart, sheet.Source) is { } part)
            {
                Sheet(ctx, part, before, sheet);
            }
        }
        // Renamed sheets: what the model does not hold (charts read from the file, the file's own
        // rules, pivot caches, Excel's names) follows the new name, as Excel does.
        var renames = model.Sheets
            .Select(s => (Before: original.Sheets.FirstOrDefault(o => o.Source.Length > 0 && o.Source == s.Source)?.Name, After: s.Name))
            .Where(r => r.Before is not null && r.Before != r.After)
            .Select(r => (From: r.Before!, To: r.After))
            .ToList();
        Sheets(ctx);
        if (renames.Count > 0) Renamed(ctx, renames);
        if (!model.Names.SequenceEqual(original.Names) || SheetListChanged(ctx)) Names(ctx, renames);
        if (ctx.Recalculate) Recalculate(ctx);
        if (ctx.DynamicArrays && workbookPart.CellMetadataPart is null)
        {
            using var metadata = new MemoryStream(System.Text.Encoding.UTF8.GetBytes(XlsxWriter.DynamicArrayMetadata));
            workbookPart.AddNewPart<CellMetadataPart>().FeedData(metadata);
        }
        if (ctx.Pivots.Count > 0 && workbookPart.Workbook is { } root)
        {
            PivotWriter.Register(root, ctx.Pivots);
            root.Save();
        }
        ctx.Styles.Save();
        ctx.Strings.Save();
    }

    private static WorksheetPart? FindPart(WorkbookPart workbook, string uri) =>
        workbook.WorksheetParts.FirstOrDefault(p => p.Uri.ToString() == uri);

    // ---------------------------------------------------------------- one sheet

    private static void Sheet(Context ctx, WorksheetPart part, M.Worksheet before, M.Worksheet after)
    {
        if (Comparable(before).Equals(Comparable(after)) && ctx.Model.Styles.Equals(ctx.Original.Styles)) return;
        // Decided from the models before the sheet's XML is loaded: a loaded part is saved again.
        var cells = CellsDiffer(ctx, before, after);
        var columns_ = !before.Columns.SequenceEqual(after.Columns) && !Styled(before.Columns, ctx.Original.Styles).SequenceEqual(Styled(after.Columns, ctx.Model.Styles));
        var merges = !before.Merges.SequenceEqual(after.Merges);
        var view = before.HideGridLines != after.HideGridLines || before.Zoom != after.Zoom || !Equals(before.Freeze, after.Freeze);
        var tabColor = !Equals(before.TabColor, after.TabColor);
        var print = !Equals(before.PageSetup, after.PageSetup);
        var protect = !Equals(before.Protection, after.Protection);
        var rules = !before.ConditionalFormats.SequenceEqual(after.ConditionalFormats) && !Rules(before, ctx.Original).SequenceEqual(Rules(after, ctx.Model));
        var validations = !before.Validations.SequenceEqual(after.Validations);
        var links = Links(before) != Links(after);
        var notes = NotesOf(before) != NotesOf(after);
        var tables = !before.Tables.SequenceEqual(after.Tables);
        var sparklines = !before.SparklineGroups.SequenceEqual(after.SparklineGroups);
        // Pivot tables in the model are new ones: the file's own stay in the file as they are.
        var pivots = after.PivotTables.Count > 0;
        var known = before.Drawings.Select(d => d.CreationId).ToHashSet();
        var kept = after.Drawings.Select(d => d.CreationId).ToHashSet();
        var drawings = after.Drawings.Any(d => !known.Contains(d.CreationId)) || before.Drawings.Any(d => !kept.Contains(d.CreationId));
        if (!(cells || columns_ || merges || view || tabColor || print || protect || rules || validations || links || notes || tables || drawings || sparklines || pivots)) return;
        var ws = part.Worksheet ?? throw new InvalidDataException("A worksheet part has no worksheet.");

        if (cells && Cells(ctx, ws, before, after)) ctx.Recalculate = true;

        if (columns_)
        {
            var columns = after.Clone();
            foreach (var c in columns.Columns) c.Style = c.Style > 0 ? ctx.Styles.Index(ctx.Model.Styles[(int)c.Style]) : 0;
            Set(ws, columns.Columns.Count > 0 ? SheetWriter.Columns(columns, uint.MaxValue) : null, e => e is S.Columns, Order);
        }
        if (merges)
        {
            Set(ws, after.Merges.Count > 0 ? SheetWriter.Merges(after) : null, e => e is S.MergeCells, Order);
        }
        if (view) View(ws, before, after);
        if (tabColor)
        {
            var props = ws.SheetProperties ??= new S.SheetProperties();
            props.TabColor = after.TabColor is { } tab ? StyleSheetWriter.Color<S.TabColor>(tab) : null;
        }
        if (print) Print(ws, after.PageSetup);
        if (protect) Set(ws, PrintWriter.Protection(after.Protection), e => e is S.SheetProtection, Order);
        if (rules)
        {
            foreach (var cf in ws.Elements<S.ConditionalFormatting>().ToList()) cf.Remove();
            var priority = 1;
            var anchor = ws.ChildElements.LastOrDefault(e => Array.IndexOf(Order, e.LocalName) is >= 0 and < 17);
            foreach (var cf in after.ConditionalFormats)
            {
                var element = SheetWriter.ConditionalFormat(cf, ctx.Styles, ref priority);
                if (anchor is null) ws.PrependChild(element);
                else anchor.InsertAfterSelf(element);
                anchor = element;
            }
        }
        if (validations)
        {
            Set(ws, after.Validations.Count > 0
                ? new S.DataValidations(after.Validations.Select(SheetWriter.Validation)) { Count = (uint)after.Validations.Count }
                : null, e => e is S.DataValidations, Order);
        }
        var rows = after.Rows.OrderBy(r => r.Index).ToList();
        if (links)
        {
            foreach (var link in part.HyperlinkRelationships.ToList()) part.DeleteReferenceRelationship(link);
            Set(ws, SheetWriter.Hyperlinks(part, rows), e => e is S.Hyperlinks, Order);
        }
        if (notes)
        {
            Notes(ctx, part, ws, rows);
        }
        if (tables) Tables(ctx, part, ws, before, after, rows);
        if (drawings) Drawings(ctx, part, ws, before, after);
        if (sparklines) Sparklines(ws, after);
        if (pivots) ctx.AddPivots(part, after);
        ws.Save();
    }

    /// <summary>Replaces the sparkline extension, keeping the sheet's other extensions.</summary>
    private static void Sparklines(S.Worksheet ws, M.Worksheet after)
    {
        var list = ws.GetFirstChild<S.WorksheetExtensionList>();
        foreach (var ext in list?.Elements<S.WorksheetExtension>().Where(e => string.Equals(e.Uri?.Value, SparklineWriter.Uri, StringComparison.OrdinalIgnoreCase)).ToList() ?? [])
        {
            ext.Remove();
        }
        if (SparklineWriter.Extension(after) is { } fresh)
        {
            if (list is null)
            {
                list = new S.WorksheetExtensionList();
                ws.AppendChild(list);
            }
            list.AppendChild(fresh);
        }
        else if (list is not null && !list.HasChildren) list.Remove();
    }

    /// <summary>Print setup: options, margins, page setup (edited in place, keeping printer settings) and header/footer.</summary>
    private static void Print(S.Worksheet ws, M.PageSetup? setup)
    {
        Set(ws, PrintWriter.Options(setup), e => e is S.PrintOptions, Order);
        Set(ws, PrintWriter.Margins(setup), e => e is S.PageMargins, Order);
        var fresh = PrintWriter.Setup(setup);
        if (ws.GetFirstChild<S.PageSetup>() is { } existing)
        {
            existing.Orientation = fresh?.Orientation;
            existing.PaperSize = fresh?.PaperSize;
            existing.Scale = fresh?.Scale;
            existing.FitToWidth = fresh?.FitToWidth;
            existing.FitToHeight = fresh?.FitToHeight;
        }
        else if (fresh is not null)
        {
            Set(ws, fresh, e => e is S.PageSetup, Order);
        }
        Set(ws, PrintWriter.HeaderFooter(setup), e => e is S.HeaderFooter, Order);
        var fit = PrintWriter.FitToPage(setup);
        if (fit || ws.SheetProperties?.PageSetupProperties is not null)
        {
            var props = ws.SheetProperties ??= new S.SheetProperties();
            var pr = props.PageSetupProperties ??= new S.PageSetupProperties();
            pr.FitToPage = fit ? true : null;
        }
    }

    /// <summary>Whether any cell or row differs in content, formula or look.</summary>
    private static bool CellsDiffer(Context ctx, M.Worksheet before, M.Worksheet after)
    {
        var oldRows = before.Rows.ToDictionary(r => r.Index);
        var newRows = after.Rows.ToDictionary(r => r.Index);
        foreach (var index in oldRows.Keys.Union(newRows.Keys))
        {
            oldRows.TryGetValue(index, out var o);
            newRows.TryGetValue(index, out var n);
            if (!SameRowProps(o, n, ctx)) return true;
            var oldCells = o?.Cells.ToDictionary(c => c.Column) ?? [];
            var newCells = n?.Cells.ToDictionary(c => c.Column) ?? [];
            foreach (var column in oldCells.Keys.Union(newCells.Keys))
            {
                oldCells.TryGetValue(column, out var oc);
                newCells.TryGetValue(column, out var nc);
                if (!SameCell(oc, nc, ctx) || (oc?.Note ?? "") != (nc?.Note ?? "") || (oc?.Hyperlink ?? "") != (nc?.Hyperlink ?? "")) return true;
            }
        }
        return false;
    }

    /// <summary>CT_Worksheet child order.</summary>
    private static readonly string[] Order =
    [
        "sheetPr", "dimension", "sheetViews", "sheetFormatPr", "cols", "sheetData", "sheetCalcPr", "sheetProtection",
        "protectedRanges", "scenarios", "autoFilter", "sortState", "dataConsolidate", "customSheetViews", "mergeCells",
        "phoneticPr", "conditionalFormatting", "dataValidations", "hyperlinks", "printOptions", "pageMargins", "pageSetup",
        "headerFooter", "rowBreaks", "colBreaks", "customProperties", "cellWatches", "ignoredErrors", "smartTags",
        "drawing", "legacyDrawing", "legacyDrawingHF", "drawingHF", "picture", "oleObjects", "controls", "webPublishItems",
        "tableParts", "extLst",
    ];

    private static void Set(S.Worksheet ws, OpenXmlElement? replacement, Func<OpenXmlElement, bool> matches, string[] order)
    {
        var existing = ws.ChildElements.Where(matches).ToList();
        if (replacement is null)
        {
            foreach (var e in existing) e.Remove();
            return;
        }
        if (existing.Count > 0)
        {
            existing[0].InsertBeforeSelf(replacement);
            foreach (var e in existing) e.Remove();
            return;
        }
        var rank = Array.IndexOf(order, replacement.LocalName);
        var next = ws.ChildElements.FirstOrDefault(c => Array.IndexOf(order, c.LocalName) > rank);
        if (next is not null) next.InsertBeforeSelf(replacement);
        else ws.AppendChild(replacement);
    }

    /// <summary>A sheet without its identity, and with drawings reduced to which ones there are.</summary>
    private static M.Worksheet Comparable(M.Worksheet sheet)
    {
        var s = sheet.Clone();
        s.CreationId = "";
        s.Source = "";
        s.Drawings.Clear();
        foreach (var d in sheet.Drawings) s.Drawings.Add(new M.Drawing { CreationId = d.CreationId });
        return s;
    }

    private static IEnumerable<string> Styled(IEnumerable<M.ColumnProps> columns, IList<M.CellStyle> styles) =>
        columns.Select(c => $"{c.First}:{c.Last}:{(c.HasWidth ? c.Width : -1)}:{c.Hidden}:{StyleKey(styles, c.Style)}");

    private static IEnumerable<string> Rules(M.Worksheet sheet, M.Workbook wb) =>
        sheet.ConditionalFormats.Select(cf => cf.ToString());

    private static string StyleKey(IList<M.CellStyle> styles, uint index)
    {
        var s = (index < styles.Count ? styles[(int)index] : new M.CellStyle()).Clone();
        if (s.NumberFormat == "General") s.NumberFormat = "";
        return s.ToString();
    }

    private static string Links(M.Worksheet sheet) =>
        string.Join("|", sheet.Rows.SelectMany(r => r.Cells.Where(c => c.Hyperlink.Length > 0).Select(c => $"{r.Index},{c.Column}={c.Hyperlink}")));

    private static string NotesOf(M.Worksheet sheet) =>
        string.Join("|", sheet.Rows.SelectMany(r => r.Cells.Where(c => c.Note.Length > 0).Select(c => $"{r.Index},{c.Column}={c.Note}")));

    // ---------------------------------------------------------------- cells

    /// <summary>Rewrites changed cells and rows; returns whether any value or formula changed.</summary>
    private static bool Cells(Context ctx, S.Worksheet ws, M.Worksheet before, M.Worksheet after)
    {
        var data = ws.GetFirstChild<S.SheetData>() ?? ws.InsertAfter(new S.SheetData(), ws.GetFirstChild<S.Columns>() ?? (OpenXmlElement?)ws.GetFirstChild<S.SheetFormatProperties>() ?? ws.GetFirstChild<S.SheetViews>());
        var oldRows = before.Rows.ToDictionary(r => r.Index);
        var newRows = after.Rows.ToDictionary(r => r.Index);
        var xmlRows = new SortedDictionary<uint, S.Row>();
        uint next = 0;
        foreach (var row in data.Elements<S.Row>())
        {
            var index = row.RowIndex?.Value is { } ri ? ri - 1 : next;
            next = index + 1;
            row.RowIndex ??= index + 1;
            xmlRows[index] = row;
        }

        // Shared formula groups that lose a member's formula pattern are written out cell by cell.
        var groups = before.Rows.SelectMany(r => r.Cells.Where(c => c.SharedMaster.Length > 0).Select(c => (Row: r.Index, Cell: c)))
            .GroupBy(x => x.Cell.SharedMaster).ToDictionary(g => g.Key, g => g.Select(x => (x.Row, x.Cell.Column)).ToList());
        var unshare = new HashSet<string>();
        var changed = new List<(uint Row, uint Column)>();
        var seen = new HashSet<(uint Row, uint Column)>();
        var anyValue = false;

        foreach (var index in oldRows.Keys.Union(newRows.Keys))
        {
            oldRows.TryGetValue(index, out var o);
            newRows.TryGetValue(index, out var n);
            var oldCells = o?.Cells.ToDictionary(c => c.Column) ?? [];
            var newCells = n?.Cells.ToDictionary(c => c.Column) ?? [];
            foreach (var column in oldCells.Keys.Union(newCells.Keys))
            {
                oldCells.TryGetValue(column, out var oc);
                newCells.TryGetValue(column, out var nc);
                if (SameCell(oc, nc, ctx)) continue;
                if (seen.Add((index, column))) changed.Add((index, column));
                if (!SameContent(oc, nc)) anyValue = true;
                if (oc?.SharedMaster is { Length: > 0 } group) unshare.Add(group);
            }
            if (!SameRowProps(o, n, ctx)) RowProps(ctx, xmlRows, data, index, n);
        }
        foreach (var group in unshare)
        {
            foreach (var at in groups[group]) if (seen.Add(at)) changed.Add(at);
        }

        foreach (var (rowIndex, column) in changed)
        {
            newRows.TryGetValue(rowIndex, out var n);
            var cell = n?.Cells.FirstOrDefault(c => c.Column == column);
            var row = RowElement(xmlRows, data, rowIndex);
            var address = CellRef.Address(rowIndex, column);
            var existing = row.Elements<S.Cell>().FirstOrDefault(c => c.CellReference?.Value == address);
            if (cell is null)
            {
                existing?.Remove();
                continue;
            }
            var model = cell.Clone();
            model.SharedMaster = "";
            model.Style = model.Style < ctx.Model.Styles.Count ? ctx.Styles.Index(ctx.Model.Styles[(int)model.Style]) : 0;
            if (model.DynamicArray && model.ArrayRange.Length > 0) ctx.DynamicArrays = true;
            var element = SheetWriter.Cell(rowIndex, model, ctx.Strings);
            if (existing is not null)
            {
                // Keep what the model does not cover (phonetic hints, value metadata) when the value stays.
                existing.InsertBeforeSelf(element);
                existing.Remove();
            }
            else
            {
                var after_ = row.Elements<S.Cell>().LastOrDefault(c => c.CellReference?.Value is { } r && CellRef.Parse(r).Column < column);
                if (after_ is null) row.PrependChild(element);
                else after_.InsertAfterSelf(element);
            }
        }
        if (changed.Count > 0 || before.Rows.Count != after.Rows.Count) Dimension(ws, after);
        return anyValue;
    }

    private static bool SameCell(M.Cell? a, M.Cell? b, Context ctx)
    {
        if (a is null || b is null) return IsBlank(a ?? b!);
        return SameContent(a, b) && a.ArrayRange == b.ArrayRange && a.DynamicArray == b.DynamicArray && Equals(a.DataTable, b.DataTable)
            && StyleKey(ctx.Original.Styles, a.Style) == StyleKey(ctx.Model.Styles, b.Style);
    }

    private static bool IsBlank(M.Cell c) =>
        c.ValueCase == M.Cell.ValueOneofCase.None && c.Formula.Length == 0 && c.Style == 0;

    /// <summary>The same value and formula (numbers within a rounding error).</summary>
    private static bool SameContent(M.Cell? a, M.Cell? b)
    {
        if (a is null || b is null) return a is null && b is null;
        if (Strip(a.Formula) != Strip(b.Formula)) return false;
        if (a.ValueCase != b.ValueCase) return false;
        return a.ValueCase switch
        {
            M.Cell.ValueOneofCase.Number => a.Number == b.Number || Math.Abs(a.Number - b.Number) <= Tolerance * Math.Max(1e-3, Math.Max(Math.Abs(a.Number), Math.Abs(b.Number))),
            M.Cell.ValueOneofCase.Text => a.Text == b.Text,
            M.Cell.ValueOneofCase.Boolean => a.Boolean == b.Boolean,
            M.Cell.ValueOneofCase.Error => a.Error == b.Error,
            _ => true,
        };
    }

    private static string Strip(string formula) => formula.TrimStart('=');

    private static bool SameRowProps(M.CellRow? a, M.CellRow? b, Context ctx) =>
        (a?.HasHeight ?? false) == (b?.HasHeight ?? false) && (a?.Height ?? 0) == (b?.Height ?? 0)
        && (a?.Hidden ?? false) == (b?.Hidden ?? false)
        && StyleKey(ctx.Original.Styles, a?.Style ?? 0) == StyleKey(ctx.Model.Styles, b?.Style ?? 0);

    private static void RowProps(Context ctx, SortedDictionary<uint, S.Row> rows, S.SheetData data, uint index, M.CellRow? model)
    {
        var row = RowElement(rows, data, index);
        if (model?.HasHeight == true)
        {
            row.Height = model.Height;
            row.CustomHeight = true;
        }
        else
        {
            row.Height = null;
            row.CustomHeight = null;
        }
        row.Hidden = model?.Hidden == true ? true : null;
        if (model is { Style: > 0 } && model.Style < ctx.Model.Styles.Count)
        {
            row.StyleIndex = ctx.Styles.Index(ctx.Model.Styles[(int)model.Style]);
            row.CustomFormat = true;
        }
        else
        {
            row.StyleIndex = null;
            row.CustomFormat = null;
        }
    }

    private static S.Row RowElement(SortedDictionary<uint, S.Row> rows, S.SheetData data, uint index)
    {
        if (rows.TryGetValue(index, out var row)) return row;
        row = new S.Row { RowIndex = index + 1 };
        var after = rows.Where(r => r.Key < index).Select(r => r.Value).LastOrDefault();
        if (after is null) data.PrependChild(row);
        else after.InsertAfterSelf(row);
        rows[index] = row;
        return row;
    }

    private static void Dimension(S.Worksheet ws, M.Worksheet sheet)
    {
        var cells = sheet.Rows.SelectMany(r => r.Cells.Select(c => (r.Index, c.Column))).ToList();
        var reference = cells.Count == 0 ? "A1" : CellRef.Range(cells.Min(c => c.Index), cells.Min(c => c.Column), cells.Max(c => c.Index), cells.Max(c => c.Column));
        if (ws.SheetDimension is { } dim) dim.Reference = reference;
    }

    // ---------------------------------------------------------------- views, notes, tables, drawings

    private static void View(S.Worksheet ws, M.Worksheet before, M.Worksheet after)
    {
        var view = ws.SheetViews?.GetFirstChild<S.SheetView>();
        if (view is null) return;
        if (before.HideGridLines != after.HideGridLines) view.ShowGridLines = after.HideGridLines ? false : null;
        if (before.Zoom != after.Zoom) view.ZoomScale = after.Zoom > 0 ? after.Zoom : null;
        if (!Equals(before.Freeze, after.Freeze))
        {
            foreach (var e in view.Elements<S.Pane>().ToList()) e.Remove();
            foreach (var e in view.Elements<S.Selection>().ToList()) e.Remove();
            var built = SheetWriter.View(after, false);
            foreach (var child in built.ChildElements) view.AppendChild(child.CloneNode(true));
        }
    }

    private static void Notes(Context ctx, WorksheetPart part, S.Worksheet ws, List<M.CellRow> rows)
    {
        if (part.WorksheetCommentsPart is { } comments) part.DeletePart(comments);
        if (ws.GetFirstChild<S.LegacyDrawing>() is { Id.Value: { } vmlId } legacy)
        {
            try { part.DeletePart(vmlId); }
            catch (ArgumentOutOfRangeException) { }
            legacy.Remove();
        }
        var notes = rows.SelectMany(r => r.Cells.Where(c => c.Note.Length > 0).Select(c => (Row: r.Index, Cell: c))).ToList();
        if (notes.Count == 0) return;
        // A high sheet number keeps the notes' shape ids clear of the workbook's other drawings.
        Set(ws, SheetWriter.Notes(part, notes, 900 + ctx.Workbook.WorksheetParts.Count()), e => e is S.LegacyDrawing, Order);
    }

    private static void Tables(Context ctx, WorksheetPart part, S.Worksheet ws, M.Worksheet before, M.Worksheet after, List<M.CellRow> rows)
    {
        if (before.Tables.SequenceEqual(after.Tables)) return;
        var parts = part.TableDefinitionParts.Where(p => p.Table is not null).ToDictionary(p => p.Table!.DisplayName?.Value ?? p.Table.Name?.Value ?? "", StringComparer.OrdinalIgnoreCase);
        var list = ws.GetFirstChild<S.TableParts>();
        foreach (var t in after.Tables)
        {
            var old = before.Tables.FirstOrDefault(x => string.Equals(x.Name, t.Name, StringComparison.OrdinalIgnoreCase));
            if (old is not null && old.Equals(t)) continue;
            if (parts.TryGetValue(t.Name, out var existing))
            {
                existing.Table = SheetWriter.Table(t, rows, existing.Table!.Id?.Value ?? 1);
                existing.Table.Save();
            }
            else
            {
                var tablePart = part.AddNewPart<TableDefinitionPart>();
                tablePart.Table = SheetWriter.Table(t, rows, ctx.TableIds.Next(t.Name));
                tablePart.Table.Save();
                list ??= (S.TableParts)Insert(ws, new S.TableParts());
                list.AppendChild(new S.TablePart { Id = part.GetIdOfPart(tablePart) });
                list.Count = (uint)list.ChildElements.Count;
            }
        }
        foreach (var gone in before.Tables.Where(t => !after.Tables.Any(x => string.Equals(x.Name, t.Name, StringComparison.OrdinalIgnoreCase))))
        {
            if (!parts.TryGetValue(gone.Name, out var tablePart)) continue;
            var rid = part.GetIdOfPart(tablePart);
            list?.Elements<S.TablePart>().FirstOrDefault(p => p.Id?.Value == rid)?.Remove();
            part.DeletePart(tablePart);
        }
        if (list is not null)
        {
            list.Count = (uint)list.ChildElements.Count;
            if (list.ChildElements.Count == 0) list.Remove();
        }
    }

    private static OpenXmlElement Insert(S.Worksheet ws, OpenXmlElement element)
    {
        Set(ws, element, e => e.LocalName == element.LocalName, Order);
        return element;
    }

    /// <summary>New charts and pictures; the ones read from the file stay as they are.</summary>
    private static void Drawings(Context ctx, WorksheetPart part, S.Worksheet ws, M.Worksheet before, M.Worksheet after)
    {
        var known = before.Drawings.Select(d => d.CreationId).ToHashSet();
        var kept = after.Drawings.Select(d => d.CreationId).ToHashSet();
        if (part.DrawingsPart?.WorksheetDrawing is { } root && known.Any(id => !kept.Contains(id)))
        {
            // Anchors are numbered as the reader numbers them: those with a from-marker, in order.
            var i = 0;
            foreach (var anchor in root.ChildElements.ToList())
            {
                if (anchor is not (Xdr.TwoCellAnchor or Xdr.OneCellAnchor)) continue;
                var id = Pptx.Read.StableIds.From($"{part.DrawingsPart.Uri}#{i++}");
                if (!known.Contains(id) || kept.Contains(id)) continue;
                var rids = anchor.Descendants().SelectMany(e => e.GetAttributes()).Where(a => a.NamespaceUri == "http://schemas.openxmlformats.org/officeDocument/2006/relationships").Select(a => a.Value).ToList();
                anchor.Remove();
                var xml = root.OuterXml;
                foreach (var rid in rids)
                {
                    if (rid is null || xml.Contains($"\"{rid}\"", StringComparison.Ordinal)) continue;
                    try { part.DrawingsPart.DeletePart(rid); }
                    catch (ArgumentOutOfRangeException) { }
                }
            }
            root.Save();
        }
        var added = after.Drawings.Where(d => !known.Contains(d.CreationId)).ToList();
        if (added.Count == 0) return;
        var drawings = part.DrawingsPart;
        if (drawings is null)
        {
            drawings = part.AddNewPart<DrawingsPart>();
            DrawingWriter.Write(drawings, new M.Worksheet { Drawings = { added } }, ctx.Images);
            drawings.WorksheetDrawing!.Save();
            Set(ws, new S.Drawing { Id = part.GetIdOfPart(drawings) }, e => e is S.Drawing, Order);
            return;
        }
        DrawingWriter.Append(drawings, added, ctx.Images);
    }

    // ---------------------------------------------------------------- sheets, names, calculation

    private static bool SheetListChanged(Context ctx) =>
        !ctx.Model.Sheets.Select(s => (s.Source, s.Name, s.State)).SequenceEqual(ctx.Original.Sheets.Select(s => (s.Source, s.Name, s.State)))
        || ctx.Model.ActiveSheet != ctx.Original.ActiveSheet;

    private static void Sheets(Context ctx)
    {
        if (!SheetListChanged(ctx)) return;
        var workbook = ctx.Workbook.Workbook!;
        var sheets = workbook.Sheets ??= new S.Sheets();
        var entries = sheets.Elements<S.Sheet>().ToList();
        var byUri = new Dictionary<string, S.Sheet>();
        foreach (var e in entries)
        {
            if (e.Id?.Value is { } rid && ctx.Workbook.GetPartById(rid) is WorksheetPart wp) byUri[wp.Uri.ToString()] = e;
        }
        var nextId = entries.Select(e => e.SheetId?.Value ?? 0).DefaultIfEmpty(0u).Max() + 1;
        var order = new List<S.Sheet>();
        foreach (var (sheet, i) in ctx.Model.Sheets.Select((s, i) => (s, i)))
        {
            if (sheet.Source.Length > 0 && byUri.Remove(sheet.Source, out var entry))
            {
                entry.Name = sheet.Name;
                entry.State = sheet.State is "hidden" or "veryHidden" ? new S.SheetStateValues(sheet.State) : null;
                order.Add(entry);
                continue;
            }
            // A new sheet, written in full with the workbook's own strings and styles.
            var part = ctx.Workbook.AddNewPart<WorksheetPart>();
            var model = sheet.Clone();
            foreach (var cell in model.Rows.SelectMany(r => r.Cells))
            {
                cell.Style = cell.Style < ctx.Model.Styles.Count ? ctx.Styles.Index(ctx.Model.Styles[(int)cell.Style]) : 0;
                if (cell.DynamicArray && cell.ArrayRange.Length > 0) ctx.DynamicArrays = true;
            }
            foreach (var row in model.Rows) row.Style = row.Style > 0 && row.Style < ctx.Model.Styles.Count ? ctx.Styles.Index(ctx.Model.Styles[(int)row.Style]) : 0;
            foreach (var col in model.Columns) col.Style = col.Style > 0 && col.Style < ctx.Model.Styles.Count ? ctx.Styles.Index(ctx.Model.Styles[(int)col.Style]) : 0;
            SheetWriter.Write(part, model, 500 + i, false, int.MaxValue, ctx.Styles, ctx.Strings, ctx.Images, ctx.TableIds);
            ctx.AddPivots(part, model);
            part.Worksheet!.Save();
            var newEntry = new S.Sheet { Name = sheet.Name, SheetId = nextId++, Id = ctx.Workbook.GetIdOfPart(part) };
            if (sheet.State is "hidden" or "veryHidden") newEntry.State = new S.SheetStateValues(sheet.State);
            order.Add(newEntry);
            ctx.Recalculate = true;
        }
        // Sheets the model no longer has.
        foreach (var (uri, entry) in byUri)
        {
            if (FindPart(ctx.Workbook, uri) is { } gone) ctx.Workbook.DeletePart(gone);
            ctx.Recalculate = true;
        }
        sheets.RemoveAllChildren();
        foreach (var e in order) sheets.AppendChild(e.Parent is null ? e : (S.Sheet)e.CloneNode(true));
        var view = workbook.BookViews?.GetFirstChild<S.WorkbookView>();
        if (view is not null)
        {
            view.ActiveTab = ctx.Model.ActiveSheet > 0 ? ctx.Model.ActiveSheet : null;
            view.FirstSheet = null;
        }
        // Only the active sheet is selected.
        var active = (int)ctx.Model.ActiveSheet;
        for (var i = 0; i < order.Count; i++)
        {
            if (order[i].Id?.Value is not { } rid || ctx.Workbook.GetPartById(rid) is not WorksheetPart wp || wp.Worksheet?.SheetViews?.GetFirstChild<S.SheetView>() is not { } sv) continue;
            var selected = i == active;
            if ((sv.TabSelected?.Value ?? false) == selected) continue;
            sv.TabSelected = selected ? true : null;
            wp.Worksheet.Save();
        }
        workbook.Save();
    }

    private static string Rename(string formula, List<(string From, string To)> renames)
    {
        // Through a placeholder, so swapping two sheets' names doesn't rename twice.
        var marked = renames.Select((r, i) => (r.From, Mark: $"\u0001{i}\u0001", r.To)).ToList();
        foreach (var r in marked) formula = FormulaShift.RenameSheet(formula, r.From, r.Mark);
        foreach (var r in marked) formula = formula.Replace(FormulaShift.QuoteSheet(r.Mark), FormulaShift.QuoteSheet(r.To));
        return formula;
    }

    private static void Renamed(Context ctx, List<(string From, string To)> renames)
    {
        void Fix(OpenXmlLeafTextElement? f)
        {
            if (f?.Text is { Length: > 0 } text && Rename(text, renames) is var next && next != text) f.Text = next;
        }
        foreach (var part in ctx.Workbook.WorksheetParts)
        {
            if (part.Worksheet is not { } ws) continue;
            var before = ws.OuterXml;
            foreach (var f in ws.Descendants<S.ConditionalFormatting>().SelectMany(c => c.Descendants<S.Formula>())) Fix(f);
            foreach (var v in ws.Descendants<S.DataValidation>())
            {
                Fix(v.Formula1);
                Fix(v.Formula2);
            }
            if (ws.OuterXml != before) ws.Save();
            foreach (var chart in part.DrawingsPart?.ChartParts ?? [])
            {
                if (chart.ChartSpace is not { } space) continue;
                var changed = false;
                foreach (var f in space.Descendants<DocumentFormat.OpenXml.Drawing.Charts.Formula>())
                {
                    var next = Rename(f.Text, renames);
                    if (next != f.Text)
                    {
                        f.Text = next;
                        changed = true;
                    }
                }
                if (changed) space.Save();
            }
        }
        foreach (var cache in ctx.Workbook.PivotTableCacheDefinitionParts)
        {
            if (cache.PivotCacheDefinition?.CacheSource?.WorksheetSource is not { Sheet.Value: { } sheet } source) continue;
            var to = renames.FirstOrDefault(r => string.Equals(r.From, sheet, StringComparison.OrdinalIgnoreCase)).To;
            if (to is null) continue;
            source.Sheet = to;
            cache.PivotCacheDefinition.Save();
        }
    }

    private static void Names(Context ctx, List<(string From, string To)> renames)
    {
        var workbook = ctx.Workbook.Workbook!;
        var names = new S.DefinedNames();
        foreach (var n in ctx.Model.Names)
        {
            var entry = new S.DefinedName(n.RefersTo.TrimStart('=')) { Name = n.Name };
            if (n.HasSheet && n.Sheet < ctx.Model.Sheets.Count) entry.LocalSheetId = n.Sheet;
            if (n.Comment.Length > 0) entry.Comment = n.Comment;
            if (n.Hidden) entry.Hidden = true;
            names.AppendChild(entry);
        }
        // Names Excel keeps for itself (print areas, filter databases) on sheets that still exist.
        foreach (var kept in workbook.DefinedNames?.Elements<S.DefinedName>() ?? [])
        {
            var name = kept.Name?.Value ?? "";
            if (!name.StartsWith("_xlnm.", StringComparison.Ordinal) || ctx.Model.Names.Any(n => n.Name == name)) continue;
            if (kept.LocalSheetId?.Value is { } local)
            {
                var source = local < ctx.Original.Sheets.Count ? ctx.Original.Sheets[(int)local].Source : "";
                var now = ctx.Model.Sheets.ToList().FindIndex(s => s.Source == source && source.Length > 0);
                if (now < 0) continue;
                var copy = (S.DefinedName)kept.CloneNode(true);
                copy.LocalSheetId = (uint)now;
                if (renames.Count > 0) copy.Text = Rename(copy.Text, renames);
                names.AppendChild(copy);
            }
        }
        workbook.DefinedNames?.Remove();
        if (names.HasChildren)
        {
            var before = workbook.ChildElements.FirstOrDefault(c => c.LocalName is "calcPr" or "oleSize" or "customWorkbookViews" or "pivotCaches" or "smartTagPr" or "smartTagTypes" or "webPublishing" or "fileRecoveryPr" or "webPublishObjects" or "extLst");
            if (before is not null) before.InsertBeforeSelf(names);
            else workbook.AppendChild(names);
        }
        workbook.Save();
    }

    /// <summary>Values changed: Excel recomputes everything on open and rebuilds its calculation chain.</summary>
    private static void Recalculate(Context ctx)
    {
        if (ctx.Workbook.CalculationChainPart is { } chain) ctx.Workbook.DeletePart(chain);
        var workbook = ctx.Workbook.Workbook!;
        var calc = workbook.CalculationProperties;
        if (calc is null)
        {
            calc = new S.CalculationProperties { CalculationId = 191029 };
            var before = workbook.ChildElements.FirstOrDefault(c => c.LocalName is "oleSize" or "customWorkbookViews" or "pivotCaches" or "smartTagPr" or "smartTagTypes" or "webPublishing" or "fileRecoveryPr" or "webPublishObjects" or "extLst");
            if (before is not null) before.InsertBeforeSelf(calc);
            else workbook.AppendChild(calc);
        }
        calc.FullCalculationOnLoad = true;
        workbook.Save();
    }
}
