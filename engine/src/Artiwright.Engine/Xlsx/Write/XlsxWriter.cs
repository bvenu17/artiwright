using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using Artiwright.Engine.Pptx.Write;
using A = DocumentFormat.OpenXml.Drawing;
using M = Artiwright.Model.V1;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace Artiwright.Engine.Xlsx.Write;

/// <summary>Converts an Artiwright Document (protobuf) holding a workbook into .xlsx bytes.</summary>
public static class XlsxWriter
{
    private static readonly char[] BadSheetChars = ['[', ']', ':', '*', '?', '/', '\\'];

    public static byte[] Write(byte[] documentProto)
    {
        var document = M.Document.Parser.ParseFrom(documentProto);
        if (document.BodyCase != M.Document.BodyOneofCase.Workbook)
        {
            throw new ArgumentException("Document does not contain a workbook.", nameof(documentProto));
        }
        using var output = new MemoryStream();
        Write(document.Workbook, output);
        return output.ToArray();
    }

    public static void Write(M.Workbook model, Stream output)
    {
        if (model.Sheets.Count == 0)
        {
            throw new ArgumentException("A workbook needs at least one sheet.");
        }
        CheckSheetNames(model);

        using var package = SpreadsheetDocument.Create(output, SpreadsheetDocumentType.Workbook);
        var workbookPart = package.AddWorkbookPart();

        var theme = ThemeValues.From(model.Theme);
        var themePart = workbookPart.AddNewPart<ThemePart>();
        themePart.Theme = new A.Theme(Templates.Theme(theme));

        var styles = new StyleSheetWriter(model.Styles, theme.MinorLatin);
        var strings = new SharedStrings();
        var images = model.Images.DistinctBy(i => i.Id).ToDictionary(i => i.Id);
        var tableIds = new TableIds();

        var sheets = new S.Sheets();
        var pivotCaches = new List<S.PivotCache>();
        uint nextCacheId = 1;
        uint sheetId = 1;
        for (var i = 0; i < model.Sheets.Count; i++)
        {
            var sheet = model.Sheets[i];
            var part = workbookPart.AddNewPart<WorksheetPart>();
            SheetWriter.Write(part, sheet, i, i == (int)model.ActiveSheet, model.Styles.Count, styles, strings, images, tableIds);
            pivotCaches.AddRange(PivotWriter.Write(workbookPart, part, sheet, ref nextCacheId));
            var entry = new S.Sheet { Name = sheet.Name, SheetId = sheetId++, Id = workbookPart.GetIdOfPart(part) };
            if (sheet.State is "hidden" or "veryHidden")
            {
                entry.State = new S.SheetStateValues(sheet.State);
            }
            else if (sheet.State.Length > 0 && sheet.State != "visible")
            {
                throw new ArgumentException($"Sheet state must be \"visible\", \"hidden\" or \"veryHidden\"; got \"{sheet.State}\".");
            }
            sheets.AppendChild(entry);
        }
        if (model.ActiveSheet >= model.Sheets.Count || model.Sheets[(int)model.ActiveSheet].State is "hidden" or "veryHidden")
        {
            throw new ArgumentException("The active sheet must be a visible sheet of the workbook.");
        }

        var workbook = new S.Workbook(
            // No defaultThemeVersion: with it, Excel for Mac replaces the workbook's own theme with the
            // built-in Office theme of that version, so theme colors and fonts would be ignored.
            new S.WorkbookProperties(),
            new S.BookViews(new S.WorkbookView { ActiveTab = model.ActiveSheet }),
            sheets);
        if (model.Names.Count > 0)
        {
            workbook.AppendChild(DefinedNames(model));
        }
        // Excel recomputes every formula when it opens the file, so results are right even where no
        // cached value was written.
        workbook.AppendChild(new S.CalculationProperties { CalculationId = 191029, FullCalculationOnLoad = true });
        PivotWriter.Register(workbook, pivotCaches);
        workbookPart.Workbook = workbook;

        if (model.Sheets.Any(s => s.Rows.Any(r => r.Cells.Any(c => c.DynamicArray && c.ArrayRange.Length > 0))))
        {
            var metadata = workbookPart.AddNewPart<CellMetadataPart>();
            using var stream = new MemoryStream(System.Text.Encoding.UTF8.GetBytes(DynamicArrayMetadata));
            metadata.FeedData(stream);
        }

        var stylesPart = workbookPart.AddNewPart<WorkbookStylesPart>();
        stylesPart.Stylesheet = styles.Build();
        if (strings.Count > 0)
        {
            var stringsPart = workbookPart.AddNewPart<SharedStringTablePart>();
            stringsPart.SharedStringTable = strings.Build();
        }
    }

    /// <summary>
    /// The cell metadata Excel 365 uses to mark a formula as a dynamic array (MS-XLSX XLDAPR):
    /// cells with cm="1" spill instead of showing as {legacy array formulas}.
    /// </summary>
    internal const string DynamicArrayMetadata =
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
        + "<metadata xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:xda=\"http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray\">"
        + "<metadataTypes count=\"1\"><metadataType name=\"XLDAPR\" minSupportedVersion=\"120000\" copy=\"1\" pasteAll=\"1\" pasteValues=\"1\" merge=\"1\" splitFirst=\"1\" rowColShift=\"1\" clearFormats=\"1\" clearComments=\"1\" assign=\"1\" coerce=\"1\" cellMeta=\"1\"/></metadataTypes>"
        + "<futureMetadata name=\"XLDAPR\" count=\"1\"><bk><extLst><ext uri=\"{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}\"><xda:dynamicArrayProperties fDynamic=\"1\" fCollapsed=\"0\"/></ext></extLst></bk></futureMetadata>"
        + "<cellMetadata count=\"1\"><bk><rc t=\"1\" v=\"0\"/></bk></cellMetadata>"
        + "</metadata>";

    private static void CheckSheetNames(M.Workbook model)
    {
        var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var sheet in model.Sheets)
        {
            var name = sheet.Name;
            if (name.Length is 0 or > 31)
            {
                throw new ArgumentException($"Sheet names must be 1 to 31 characters; \"{name}\" is {name.Length}.");
            }
            if (name.IndexOfAny(BadSheetChars) >= 0 || name.StartsWith('\'') || name.EndsWith('\''))
            {
                throw new ArgumentException($"Sheet name \"{name}\" cannot contain [ ] : * ? / \\ or start or end with an apostrophe.");
            }
            if (name.Equals("History", StringComparison.OrdinalIgnoreCase))
            {
                throw new ArgumentException("\"History\" is reserved by Excel and cannot be a sheet name.");
            }
            if (!seen.Add(name))
            {
                throw new ArgumentException($"Two sheets are named \"{name}\" (names are not case-sensitive).");
            }
        }
    }

    private static S.DefinedNames DefinedNames(M.Workbook model)
    {
        var names = new S.DefinedNames();
        var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var name in model.Names)
        {
            if (name.Name.Length == 0 || name.RefersTo.Length == 0)
            {
                throw new ArgumentException("A defined name needs a name and what it refers to.");
            }
            if (!seen.Add($"{(name.HasSheet ? name.Sheet : -1)}|{name.Name}"))
            {
                throw new ArgumentException($"The name \"{name.Name}\" is defined twice in the same scope.");
            }
            var entry = new S.DefinedName(name.RefersTo.TrimStart('=')) { Name = name.Name };
            if (name.HasSheet)
            {
                if (name.Sheet >= model.Sheets.Count)
                {
                    throw new ArgumentException($"The name \"{name.Name}\" belongs to sheet {name.Sheet}, which does not exist.");
                }
                entry.LocalSheetId = name.Sheet;
            }
            if (name.Comment.Length > 0) entry.Comment = name.Comment;
            if (name.Hidden) entry.Hidden = true;
            names.AppendChild(entry);
        }
        return names;
    }
}

internal interface IStringSink
{
    /// <summary>The shared string index of a text, added if new.</summary>
    int Add(string text);
}

/// <summary>The shared string table: each distinct text once, referenced by index.</summary>
internal sealed class SharedStrings : IStringSink
{
    private readonly Dictionary<string, int> index = new(StringComparer.Ordinal);
    private readonly List<string> items = [];

    public int Count => items.Count;

    public int Add(string text)
    {
        if (!index.TryGetValue(text, out var i))
        {
            i = items.Count;
            items.Add(text);
            index[text] = i;
        }
        return i;
    }

    public S.SharedStringTable Build()
    {
        var table = new S.SharedStringTable { Count = (uint)items.Count, UniqueCount = (uint)items.Count };
        foreach (var text in items)
        {
            var t = new S.Text(text);
            if (text.Length > 0 && (char.IsWhiteSpace(text[0]) || char.IsWhiteSpace(text[^1]) || text.Contains('\n')))
            {
                t.Space = SpaceProcessingModeValues.Preserve;
            }
            table.AppendChild(new S.SharedStringItem(t));
        }
        return table;
    }
}

/// <summary>Table ids and names are unique across the workbook.</summary>
internal sealed class TableIds
{
    private readonly HashSet<string> names = new(StringComparer.OrdinalIgnoreCase);
    private uint next = 1;

    /// <summary>Ids and names already in a workbook (an opened one), so new tables do not clash.</summary>
    public void Taken(string name, uint id)
    {
        names.Add(name);
        next = Math.Max(next, id + 1);
    }

    public uint Next(string name)
    {
        if (!names.Add(name))
        {
            throw new ArgumentException($"Two tables are named \"{name}\" (table names are unique in a workbook).");
        }
        return next++;
    }
}
