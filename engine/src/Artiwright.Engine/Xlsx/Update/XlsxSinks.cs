using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using Google.Protobuf;
using Artiwright.Engine.Xlsx.Write;
using M = Artiwright.Model.V1;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace Artiwright.Engine.Xlsx.Update;

/// <summary>
/// An opened workbook's style sheet, extended as edits need: model styles map to the file's own
/// cell formats when equal (so untouched cells keep theirs), and new looks are appended.
/// </summary>
internal sealed class StyleAppender : IStyleSink
{
    private readonly WorkbookPart workbook;
    private readonly string bodyFont;
    private readonly Dictionary<ByteString, uint> known = [];
    private Dictionary<string, uint>? formats;
    private S.Stylesheet? loaded;
    private bool changed;

    /// <summary>The style sheet is loaded only when a look is added, so an unchanged one is not saved again.</summary>
    public StyleAppender(WorkbookPart workbook, IReadOnlyList<M.CellStyle> original, string bodyFont)
    {
        this.workbook = workbook;
        this.bodyFont = bodyFont;
        for (var i = 0; i < original.Count; i++) known.TryAdd(Key(original[i]), (uint)i);
    }

    private S.Stylesheet sheet
    {
        get
        {
            if (loaded is not null) return loaded;
            var part = workbook.WorkbookStylesPart ?? workbook.AddNewPart<WorkbookStylesPart>();
            loaded = part.Stylesheet ??= new S.Stylesheet();
            formats = [];
            foreach (var f in loaded.NumberingFormats?.Elements<S.NumberingFormat>() ?? [])
            {
                if (f.FormatCode?.Value is { } code && f.NumberFormatId?.Value is { } id) formats.TryAdd(code, id);
            }
            return loaded;
        }
    }

    private static ByteString Key(M.CellStyle style)
    {
        var s = style.Clone();
        if (s.NumberFormat == "General") s.NumberFormat = "";
        return s.ToByteString();
    }

    /// <summary>The file's cell format index for a model style, appending one when the file has none like it.</summary>
    public uint Index(M.CellStyle style)
    {
        var key = Key(style);
        if (known.TryGetValue(key, out var index)) return index;
        var xf = CellFormat(style);
        var list = sheet.CellFormats ??= new S.CellFormats();
        list.AppendChild(xf);
        list.Count = (uint)list.ChildElements.Count;
        index = (uint)(list.ChildElements.Count - 1);
        known[key] = index;
        changed = true;
        return index;
    }

    public uint Differential(M.CellStyle look)
    {
        var dxf = new S.DifferentialFormat();
        if (look.Font is { } f) dxf.AppendChild(StyleSheetWriter.FontElement(f, true, bodyFont));
        if (look.NumberFormat.Length > 0) dxf.AppendChild(new S.NumberingFormat { NumberFormatId = NumberFormatId(look.NumberFormat), FormatCode = look.NumberFormat });
        if (look.Fill is { } fill && (fill.Pattern.Length > 0 || fill.Gradient is not null)) dxf.AppendChild(StyleSheetWriter.Fill(fill, differential: true));
        if (look.Alignment is { } a) dxf.AppendChild(StyleSheetWriter.Alignment(a));
        if (look.Borders is { } b) dxf.AppendChild(StyleSheetWriter.Border(b));
        var list = sheet.DifferentialFormats;
        if (list is null)
        {
            list = new S.DifferentialFormats();
            Insert(list, ["tableStyles", "colors", "extLst"]);
        }
        list.AppendChild(dxf);
        list.Count = (uint)list.ChildElements.Count;
        changed = true;
        return (uint)(list.ChildElements.Count - 1);
    }

    public void Save()
    {
        if (changed) loaded?.Save();
    }

    private S.CellFormat CellFormat(M.CellStyle style)
    {
        var font = Append(sheet.Fonts ??= Insert(new S.Fonts(), ["fills", "borders", "cellStyleXfs", "cellXfs"]), StyleSheetWriter.FontElement(style.Font ?? new M.CellFont(), false, bodyFont));
        uint fill = 0;
        if (style.Fill is { } f && (f.Pattern.Length > 0 || f.Gradient is not null))
        {
            fill = Append(sheet.Fills ??= Insert(new S.Fills(), ["borders", "cellStyleXfs", "cellXfs"]), StyleSheetWriter.Fill(f, differential: false));
        }
        var border = Append(sheet.Borders ??= Insert(new S.Borders(), ["cellStyleXfs", "cellXfs"]), StyleSheetWriter.Border(style.Borders ?? new M.StyleBorders()));
        var numFmt = style.NumberFormat is { Length: > 0 } code && code != "General" ? NumberFormatId(code) : 0;
        var xf = new S.CellFormat { NumberFormatId = numFmt, FontId = font, FillId = fill, BorderId = border, FormatId = 0 };
        if (numFmt != 0) xf.ApplyNumberFormat = true;
        if (font != 0) xf.ApplyFont = true;
        if (fill != 0) xf.ApplyFill = true;
        if (border != 0) xf.ApplyBorder = true;
        if (style.Alignment is { } a && StyleSheetWriter.Alignment(a) is { HasAttributes: true } alignment)
        {
            xf.ApplyAlignment = true;
            xf.AppendChild(alignment);
        }
        if (style.HasLocked || style.HiddenFormula)
        {
            xf.ApplyProtection = true;
            var protection = new S.Protection();
            if (style.HasLocked) protection.Locked = style.Locked;
            if (style.HiddenFormula) protection.Hidden = true;
            xf.AppendChild(protection);
        }
        return xf;
    }

    /// <summary>The index of an element in a list (font, fill, border), appending it when new.</summary>
    private static uint Append(OpenXmlCompositeElement list, OpenXmlElement element)
    {
        var xml = element.OuterXml;
        var i = 0u;
        foreach (var existing in list.ChildElements)
        {
            if (existing.OuterXml == xml) return i;
            i++;
        }
        list.AppendChild(element);
        if (list.GetAttributes().Any(a => a.LocalName == "count")) list.SetAttribute(new OpenXmlAttribute("count", "", list.ChildElements.Count.ToString(System.Globalization.CultureInfo.InvariantCulture)));
        return i;
    }

    private uint NumberFormatId(string code)
    {
        if (StyleSheetWriter.BuiltIn.TryGetValue(code, out var builtIn)) return builtIn;
        var list = sheet.NumberingFormats;
        if (formats!.TryGetValue(code, out var id)) return id;
        id = Math.Max(163, formats.Values.DefaultIfEmpty(163u).Max()) + 1;
        if (list is null)
        {
            list = new S.NumberingFormats();
            sheet.PrependChild(list);
        }
        list.AppendChild(new S.NumberingFormat { NumberFormatId = id, FormatCode = code });
        list.Count = (uint)list.ChildElements.Count;
        formats[code] = id;
        return id;
    }

    /// <summary>Inserts a missing list before the first of `before` present, else at the end.</summary>
    private T Insert<T>(T element, string[] before) where T : OpenXmlElement
    {
        var next = sheet.ChildElements.FirstOrDefault(c => before.Contains(c.LocalName));
        if (next is not null) next.InsertBeforeSelf(element);
        else sheet.AppendChild(element);
        return element;
    }
}

/// <summary>An opened workbook's shared string table, appended to for new text.</summary>
internal sealed class StringAppender : IStringSink
{
    private readonly WorkbookPart workbook;
    private SharedStringTablePart? part;
    private readonly Dictionary<string, int> index = new(StringComparer.Ordinal);
    private int count;
    private bool changed;

    public StringAppender(WorkbookPart workbook, IReadOnlyList<string> existing)
    {
        this.workbook = workbook;
        part = workbook.SharedStringTablePart;
        count = existing.Count;
        for (var i = 0; i < existing.Count; i++) index.TryAdd(existing[i], i);
    }

    public int Add(string text)
    {
        if (index.TryGetValue(text, out var i)) return i;
        part ??= workbook.AddNewPart<SharedStringTablePart>();
        var table = part.SharedStringTable ??= new S.SharedStringTable();
        var t = new S.Text(text);
        if (text.Length > 0 && (char.IsWhiteSpace(text[0]) || char.IsWhiteSpace(text[^1]) || text.Contains('\n'))) t.Space = SpaceProcessingModeValues.Preserve;
        table.AppendChild(new S.SharedStringItem(t));
        i = count++;
        index[text] = i;
        changed = true;
        return i;
    }

    public void Save()
    {
        if (!changed || part?.SharedStringTable is not { } table) return;
        table.UniqueCount = (uint)table.ChildElements.Count;
        table.Count = Math.Max(table.Count?.Value ?? 0, (uint)table.ChildElements.Count);
        table.Save();
    }
}
