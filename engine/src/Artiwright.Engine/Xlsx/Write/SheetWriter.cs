using System.Globalization;
using System.Text;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using Artiwright.Engine.Common;
using M = Artiwright.Model.V1;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace Artiwright.Engine.Xlsx.Write;

/// <summary>One worksheet part: cells, sizes, views, merges, rules, links, notes, tables and drawings.</summary>
internal static class SheetWriter
{
    public static void Write(
        WorksheetPart part,
        M.Worksheet sheet,
        int index,
        bool active,
        int styleCount,
        IStyleSink styles,
        IStringSink strings,
        IReadOnlyDictionary<string, M.ImageAsset> images,
        TableIds tableIds)
    {
        var maxStyle = (uint)Math.Max(1, styleCount);
        var rows = sheet.Rows.OrderBy(r => r.Index).ToList();
        CheckRows(rows, maxStyle);

        var ws = new S.Worksheet();
        if (sheet.TabColor is not null || PrintWriter.FitToPage(sheet.PageSetup))
        {
            var props = new S.SheetProperties();
            if (sheet.TabColor is { } tab) props.TabColor = StyleSheetWriter.Color<S.TabColor>(tab);
            if (PrintWriter.FitToPage(sheet.PageSetup)) props.PageSetupProperties = new S.PageSetupProperties { FitToPage = true };
            ws.AppendChild(props);
        }
        ws.AppendChild(new S.SheetDimension { Reference = Dimension(rows) });
        ws.AppendChild(new S.SheetViews(View(sheet, active)));
        var format = new S.SheetFormatProperties { DefaultRowHeight = sheet.DefaultRowHeight > 0 ? sheet.DefaultRowHeight : 15 };
        if (sheet.DefaultRowHeight > 0) format.CustomHeight = true;
        if (sheet.DefaultColumnWidth > 0) format.DefaultColumnWidth = sheet.DefaultColumnWidth;
        ws.AppendChild(format);
        if (sheet.Columns.Count > 0)
        {
            ws.AppendChild(Columns(sheet, maxStyle));
        }
        ws.AppendChild(SheetData(rows, strings));
        if (PrintWriter.Protection(sheet.Protection) is { } protection)
        {
            ws.AppendChild(protection);
        }
        if (sheet.Merges.Count > 0)
        {
            ws.AppendChild(Merges(sheet));
        }
        var priority = 1;
        foreach (var cf in sheet.ConditionalFormats)
        {
            ws.AppendChild(ConditionalFormat(cf, styles, ref priority));
        }
        if (sheet.Validations.Count > 0)
        {
            ws.AppendChild(new S.DataValidations(sheet.Validations.Select(Validation)) { Count = (uint)sheet.Validations.Count });
        }
        var links = Hyperlinks(part, rows);
        if (links is not null)
        {
            ws.AppendChild(links);
        }
        if (PrintWriter.Options(sheet.PageSetup) is { } printOptions) ws.AppendChild(printOptions);
        ws.AppendChild(PrintWriter.Margins(sheet.PageSetup));
        if (PrintWriter.Setup(sheet.PageSetup) is { } pageSetup) ws.AppendChild(pageSetup);
        if (PrintWriter.HeaderFooter(sheet.PageSetup) is { } headerFooter) ws.AppendChild(headerFooter);
        if (sheet.Drawings.Count > 0)
        {
            var drawings = part.AddNewPart<DrawingsPart>();
            DrawingWriter.Write(drawings, sheet, images);
            ws.AppendChild(new S.Drawing { Id = part.GetIdOfPart(drawings) });
        }
        var notes = rows.SelectMany(r => r.Cells.Where(c => c.Note.Length > 0).Select(c => (Row: r.Index, Cell: c))).ToList();
        if (notes.Count > 0)
        {
            ws.AppendChild(Notes(part, notes, index));
        }
        if (sheet.Tables.Count > 0)
        {
            var parts = new S.TableParts { Count = (uint)sheet.Tables.Count };
            foreach (var table in sheet.Tables)
            {
                var tablePart = part.AddNewPart<TableDefinitionPart>();
                tablePart.Table = Table(table, rows, tableIds.Next(table.Name));
                parts.AppendChild(new S.TablePart { Id = part.GetIdOfPart(tablePart) });
            }
            ws.AppendChild(parts);
        }
        if (SparklineWriter.Extension(sheet) is { } sparklines)
        {
            ws.AppendChild(new S.WorksheetExtensionList(sparklines));
        }
        part.Worksheet = ws;
    }

    private static void CheckRows(List<M.CellRow> rows, uint maxStyle)
    {
        uint? last = null;
        foreach (var row in rows)
        {
            if (row.Index >= CellRef.MaxRows)
            {
                throw new ArgumentException($"Row {row.Index + 1} is past Excel's last row ({CellRef.MaxRows}).");
            }
            if (row.Index == last)
            {
                throw new ArgumentException($"Row {row.Index + 1} is listed twice.");
            }
            last = row.Index;
            if (row.Style >= maxStyle)
            {
                throw new ArgumentException($"Row {row.Index + 1} uses style {row.Style}, but the workbook has {maxStyle} styles.");
            }
            var seen = new HashSet<uint>();
            foreach (var cell in row.Cells)
            {
                var at = CellRef.Address(row.Index, cell.Column);
                if (cell.Column >= CellRef.MaxColumns)
                {
                    throw new ArgumentException($"Column {cell.Column + 1} is past Excel's last column (XFD).");
                }
                if (!seen.Add(cell.Column))
                {
                    throw new ArgumentException($"Cell {at} is listed twice.");
                }
                if (cell.Style >= maxStyle)
                {
                    throw new ArgumentException($"Cell {at} uses style {cell.Style}, but the workbook has {maxStyle} styles.");
                }
                if (cell.ValueCase == M.Cell.ValueOneofCase.Text && cell.Text.Length > 32_767)
                {
                    throw new ArgumentException($"Cell {at} has {cell.Text.Length} characters; Excel allows 32,767.");
                }
                if (cell.Formula.Length > 8_192)
                {
                    throw new ArgumentException($"The formula in {at} is {cell.Formula.Length} characters; Excel allows 8,192.");
                }
            }
        }
    }

    private static string Dimension(List<M.CellRow> rows)
    {
        var cells = rows.SelectMany(r => r.Cells.Select(c => (r.Index, c.Column))).ToList();
        if (cells.Count == 0)
        {
            return "A1";
        }
        return CellRef.Range(cells.Min(c => c.Index), cells.Min(c => c.Column), cells.Max(c => c.Index), cells.Max(c => c.Column));
    }

    internal static S.SheetView View(M.Worksheet sheet, bool active)
    {
        var view = new S.SheetView { WorkbookViewId = 0 };
        if (active) view.TabSelected = true;
        if (sheet.HideGridLines) view.ShowGridLines = false;
        if (sheet.Zoom > 0)
        {
            if (sheet.Zoom is < 10 or > 400)
            {
                throw new ArgumentException($"Zoom must be 10 to 400 percent; got {sheet.Zoom}.");
            }
            view.ZoomScale = sheet.Zoom;
        }
        var selected = sheet.ActiveCell.Length > 0 ? sheet.ActiveCell : null;
        if (selected is not null)
        {
            CellRef.Parse(selected);
        }
        if (sheet.Freeze is { } f && (f.Rows > 0 || f.Columns > 0))
        {
            var pane = f.Rows > 0 && f.Columns > 0 ? S.PaneValues.BottomRight : f.Rows > 0 ? S.PaneValues.BottomLeft : S.PaneValues.TopRight;
            var topLeft = CellRef.Address(f.Rows, f.Columns);
            var p = new S.Pane { TopLeftCell = topLeft, ActivePane = pane, State = S.PaneStateValues.Frozen };
            if (f.Columns > 0) p.HorizontalSplit = f.Columns;
            if (f.Rows > 0) p.VerticalSplit = f.Rows;
            view.AppendChild(p);
            var cell = selected ?? topLeft;
            view.AppendChild(new S.Selection { Pane = pane, ActiveCell = cell, SequenceOfReferences = new ListValue<StringValue> { InnerText = cell } });
        }
        else if (selected is not null)
        {
            view.AppendChild(new S.Selection { ActiveCell = selected, SequenceOfReferences = new ListValue<StringValue> { InnerText = selected } });
        }
        return view;
    }

    internal static S.Columns Columns(M.Worksheet sheet, uint maxStyle)
    {
        var columns = new S.Columns();
        uint next = 0;
        foreach (var c in sheet.Columns.OrderBy(c => c.First))
        {
            if (c.Last < c.First || c.Last >= CellRef.MaxColumns)
            {
                throw new ArgumentException($"Column run {c.First + 1}–{c.Last + 1} is not valid.");
            }
            if (c.First < next)
            {
                throw new ArgumentException($"Column {CellRef.Column(c.First)} is in two column runs.");
            }
            if (c.Style >= maxStyle)
            {
                throw new ArgumentException($"Column {CellRef.Column(c.First)} uses style {c.Style}, but the workbook has {maxStyle} styles.");
            }
            next = c.Last + 1;
            var defaultWidth = sheet.DefaultColumnWidth > 0 ? sheet.DefaultColumnWidth + 0.7109375 : 9.140625;
            var column = new S.Column { Min = c.First + 1, Max = c.Last + 1, Width = c.HasWidth ? c.Width : defaultWidth };
            if (c.HasWidth) column.CustomWidth = true;
            if (c.Hidden) column.Hidden = true;
            if (c.Style > 0) column.Style = c.Style;
            columns.AppendChild(column);
        }
        return columns;
    }

    internal static S.SheetData SheetData(List<M.CellRow> rows, IStringSink strings)
    {
        var data = new S.SheetData();
        foreach (var row in rows)
        {
            var r = new S.Row { RowIndex = row.Index + 1 };
            if (row.HasHeight)
            {
                if (row.Height is < 0 or > 409)
                {
                    throw new ArgumentException($"Row {row.Index + 1} height must be 0 to 409 points; got {row.Height}.");
                }
                r.Height = row.Height;
                r.CustomHeight = true;
            }
            if (row.Hidden) r.Hidden = true;
            if (row.Style > 0)
            {
                r.StyleIndex = row.Style;
                r.CustomFormat = true;
            }
            foreach (var cell in row.Cells.OrderBy(c => c.Column))
            {
                r.AppendChild(Cell(row.Index, cell, strings));
            }
            data.AppendChild(r);
        }
        return data;
    }

    internal static S.Cell Cell(uint row, M.Cell cell, IStringSink strings)
    {
        var c = new S.Cell { CellReference = CellRef.Address(row, cell.Column) };
        if (cell.Style > 0) c.StyleIndex = cell.Style;
        var formula = cell.Formula.TrimStart('=');
        if (cell.DataTable is { } table)
        {
            CellRef.ParseRange(table.Range);
            var f = new S.CellFormula { FormulaType = S.CellFormulaValues.DataTable, Reference = table.Range, R1 = table.Input1 };
            if (table.TwoDimensional)
            {
                f.DataTable2D = true;
                f.R2 = table.Input2;
            }
            if (table.RowInput) f.DataTableRow = true;
            c.AppendChild(f);
            formula = "dataTable";
        }
        else if (formula.Length > 0)
        {
            var f = new S.CellFormula(formula);
            if (cell.ArrayRange.Length > 0)
            {
                CellRef.ParseRange(cell.ArrayRange);
                f.FormulaType = S.CellFormulaValues.Array;
                f.Reference = cell.ArrayRange;
                if (cell.DynamicArray)
                {
                    // Points at the workbook's dynamic-array metadata (XlsxWriter.DynamicArrayMetadata).
                    c.CellMetaIndex = 1;
                }
            }
            c.AppendChild(f);
        }
        switch (cell.ValueCase)
        {
            case M.Cell.ValueOneofCase.Number:
                if (!double.IsFinite(cell.Number))
                {
                    throw new ArgumentException($"Cell {c.CellReference} holds {cell.Number}; a cell number must be finite.");
                }
                c.AppendChild(new S.CellValue(cell.Number.ToString("R", CultureInfo.InvariantCulture)));
                break;
            case M.Cell.ValueOneofCase.Text when formula.Length > 0:
                // A formula's text result is stored inline.
                c.DataType = S.CellValues.String;
                c.AppendChild(new S.CellValue(cell.Text));
                break;
            case M.Cell.ValueOneofCase.Text:
                c.DataType = S.CellValues.SharedString;
                c.AppendChild(new S.CellValue(strings.Add(cell.Text).ToString(CultureInfo.InvariantCulture)));
                break;
            case M.Cell.ValueOneofCase.Boolean:
                c.DataType = S.CellValues.Boolean;
                c.AppendChild(new S.CellValue(cell.Boolean ? "1" : "0"));
                break;
            case M.Cell.ValueOneofCase.Error:
                if (!Errors.Contains(cell.Error))
                {
                    throw new ArgumentException($"Cell {c.CellReference}: \"{cell.Error}\" is not an Excel error value.");
                }
                c.DataType = S.CellValues.Error;
                c.AppendChild(new S.CellValue(cell.Error));
                break;
        }
        return c;
    }

    private static readonly HashSet<string> Errors =
        ["#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A", "#GETTING_DATA", "#SPILL!", "#CALC!", "#FIELD!", "#BLOCKED!", "#CONNECT!", "#BUSY!", "#UNKNOWN!"];

    internal static S.MergeCells Merges(M.Worksheet sheet)
    {
        var areas = new List<(uint, uint, uint, uint)>();
        var merges = new S.MergeCells { Count = (uint)sheet.Merges.Count };
        foreach (var range in sheet.Merges)
        {
            var area = CellRef.ParseRange(range);
            if (area.Row1 == area.Row2 && area.Column1 == area.Column2)
            {
                throw new ArgumentException($"Merge \"{range}\" is a single cell.");
            }
            if (areas.Any(a => Overlaps(a, area)))
            {
                throw new ArgumentException($"Merge \"{range}\" overlaps another merged range.");
            }
            areas.Add(area);
            merges.AppendChild(new S.MergeCell { Reference = CellRef.Range(area.Row1, area.Column1, area.Row2, area.Column2) });
        }
        return merges;
    }

    private static bool Overlaps((uint R1, uint C1, uint R2, uint C2) a, (uint R1, uint C1, uint R2, uint C2) b) =>
        a.R1 <= b.R2 && b.R1 <= a.R2 && a.C1 <= b.C2 && b.C1 <= a.C2;

    // ------------------------------------------------------------------ conditional formats

    internal static S.ConditionalFormatting ConditionalFormat(M.ConditionalFormat cf, IStyleSink styles, ref int priority)
    {
        if (cf.Ranges.Count == 0 || cf.Rules.Count == 0)
        {
            throw new ArgumentException("A conditional format needs ranges and at least one rule.");
        }
        var first = CellRef.ParseRange(cf.Ranges[0]);
        var anchor = CellRef.Address(first.Row1, first.Column1);
        var formatting = new S.ConditionalFormatting { SequenceOfReferences = new ListValue<StringValue> { InnerText = string.Join(' ', cf.Ranges.Select(r => CellRef.Relative(r))) } };
        foreach (var rule in cf.Rules)
        {
            var type = Enums.Check(new S.ConditionalFormatValues(rule.Type), "conditional format type");
            var r = new S.ConditionalFormattingRule { Type = type, Priority = rule.Priority > 0 ? (int)rule.Priority : priority };
            priority++;
            if (rule.StopIfTrue) r.StopIfTrue = true;
            var scale = rule.Type is "colorScale" or "dataBar" or "iconSet";
            if (!scale && rule.Format is { } look)
            {
                r.FormatId = styles.Differential(look);
            }
            switch (rule.Type)
            {
                case "cellIs":
                    if (rule.Operator.Length == 0 || rule.Formulas.Count == 0)
                    {
                        throw new ArgumentException("A cellIs rule needs an operator and a value.");
                    }
                    r.Operator = Enums.Check(new S.ConditionalFormattingOperatorValues(rule.Operator), "conditional format operator");
                    break;
                case "expression":
                    if (rule.Formulas.Count != 1)
                    {
                        throw new ArgumentException("An expression rule needs one formula (true where the format applies).");
                    }
                    break;
                case "containsText" or "notContainsText" or "beginsWith" or "endsWith":
                    if (rule.Text.Length == 0)
                    {
                        throw new ArgumentException($"A {rule.Type} rule needs text.");
                    }
                    r.Text = rule.Text;
                    r.Operator = rule.Type switch
                    {
                        "containsText" => S.ConditionalFormattingOperatorValues.ContainsText,
                        "notContainsText" => S.ConditionalFormattingOperatorValues.NotContains,
                        "beginsWith" => S.ConditionalFormattingOperatorValues.BeginsWith,
                        _ => S.ConditionalFormattingOperatorValues.EndsWith,
                    };
                    break;
                case "top10":
                    r.Rank = rule.Rank > 0 ? rule.Rank : 10;
                    if (rule.Percent) r.Percent = true;
                    if (rule.Bottom) r.Bottom = true;
                    break;
                case "aboveAverage":
                    if (rule.BelowAverage) r.AboveAverage = false;
                    if (rule.EqualAverage) r.EqualAverage = true;
                    if (rule.StdDev > 0) r.StdDev = (int)rule.StdDev;
                    break;
                case "timePeriod":
                    r.TimePeriod = Enums.Check(new S.TimePeriodValues(rule.TimePeriod), "time period");
                    break;
            }
            var formulas = rule.Formulas.Count > 0 ? rule.Formulas.Select(f => f.TrimStart('=')).ToList() : ImpliedFormulas(rule, anchor);
            foreach (var f in formulas)
            {
                r.AppendChild(new S.Formula(f));
            }
            switch (rule.Type)
            {
                case "colorScale":
                    r.AppendChild(ColorScale(rule.ColorScale));
                    break;
                case "dataBar":
                    r.AppendChild(DataBar(rule.DataBar));
                    break;
                case "iconSet":
                    r.AppendChild(IconSet(rule.IconSet));
                    break;
            }
            formatting.AppendChild(r);
        }
        return formatting;
    }

    /// <summary>The formula Excel writes alongside text, blank, error and date rules (relative to the range's first cell).</summary>
    private static List<string> ImpliedFormulas(M.ConditionalRule rule, string a)
    {
        var text = rule.Text.Replace("\"", "\"\"", StringComparison.Ordinal);
        string? formula = rule.Type switch
        {
            "containsText" => $"NOT(ISERROR(SEARCH(\"{text}\",{a})))",
            "notContainsText" => $"ISERROR(SEARCH(\"{text}\",{a}))",
            "beginsWith" => $"LEFT({a},LEN(\"{text}\"))=\"{text}\"",
            "endsWith" => $"RIGHT({a},LEN(\"{text}\"))=\"{text}\"",
            "containsBlanks" => $"LEN(TRIM({a}))=0",
            "notContainsBlanks" => $"LEN(TRIM({a}))>0",
            "containsErrors" => $"ISERROR({a})",
            "notContainsErrors" => $"NOT(ISERROR({a}))",
            "timePeriod" => rule.TimePeriod switch
            {
                "today" => $"FLOOR({a},1)=TODAY()",
                "yesterday" => $"FLOOR({a},1)=TODAY()-1",
                "tomorrow" => $"FLOOR({a},1)=TODAY()+1",
                "last7Days" => $"AND(TODAY()-FLOOR({a},1)<=6,FLOOR({a},1)<=TODAY())",
                "thisMonth" => $"AND(MONTH({a})=MONTH(TODAY()),YEAR({a})=YEAR(TODAY()))",
                "lastMonth" => $"AND(MONTH({a})=MONTH(EDATE(TODAY(),0-1)),YEAR({a})=YEAR(EDATE(TODAY(),0-1)))",
                "nextMonth" => $"AND(MONTH({a})=MONTH(EDATE(TODAY(),0+1)),YEAR({a})=YEAR(EDATE(TODAY(),0+1)))",
                "thisWeek" => $"AND(TODAY()-ROUNDDOWN({a},0)<=WEEKDAY(TODAY())-1,ROUNDDOWN({a},0)-TODAY()<=7-WEEKDAY(TODAY()))",
                "lastWeek" => $"AND(TODAY()-ROUNDDOWN({a},0)>=(WEEKDAY(TODAY())),TODAY()-ROUNDDOWN({a},0)<(WEEKDAY(TODAY())+7))",
                "nextWeek" => $"AND(ROUNDDOWN({a},0)-TODAY()>(7-WEEKDAY(TODAY())),ROUNDDOWN({a},0)-TODAY()<(15-WEEKDAY(TODAY())))",
                _ => throw new ArgumentException($"\"{rule.TimePeriod}\" is not a time period."),
            },
            _ => null,
        };
        return formula is null ? [] : [formula];
    }

    private static S.ConditionalFormatValueObject Point(M.ConditionalValue? v, string fallback)
    {
        var type = v?.Type is { Length: > 0 } t ? t : fallback;
        var point = new S.ConditionalFormatValueObject { Type = Enums.Check(new S.ConditionalFormatValueObjectValues(type), "conditional format value type") };
        if (type is not ("min" or "max"))
        {
            if (v is null || v.Value.Length == 0)
            {
                throw new ArgumentException($"A \"{type}\" point needs a value.");
            }
            point.Val = v.Value.TrimStart('=');
        }
        return point;
    }

    private static S.ColorScale ColorScale(M.ColorScale? scale)
    {
        if (scale is null || scale.Points.Count is < 2 or > 3 || scale.Colors.Count != scale.Points.Count)
        {
            throw new ArgumentException("A color scale needs two or three points, each with a color.");
        }
        var element = new S.ColorScale();
        foreach (var p in scale.Points)
        {
            element.AppendChild(Point(p, "num"));
        }
        foreach (var c in scale.Colors)
        {
            element.AppendChild(StyleSheetWriter.Color<S.Color>(c));
        }
        return element;
    }

    private static S.DataBar DataBar(M.DataBar? bar)
    {
        bar ??= new M.DataBar();
        var element = new S.DataBar(
            Point(bar.Min, "min"),
            Point(bar.Max, "max"),
            StyleSheetWriter.Color<S.Color>(bar.Color ?? new M.Color { Rgb = "638EC6" }));
        if (bar.HideValue) element.ShowValue = false;
        return element;
    }

    private static readonly Dictionary<string, int> IconCounts = new()
    {
        ["3Arrows"] = 3, ["3ArrowsGray"] = 3, ["3Flags"] = 3, ["3TrafficLights1"] = 3, ["3TrafficLights2"] = 3,
        ["3Signs"] = 3, ["3Symbols"] = 3, ["3Symbols2"] = 3, ["4Arrows"] = 4, ["4ArrowsGray"] = 4,
        ["4RedToBlack"] = 4, ["4Rating"] = 4, ["4TrafficLights"] = 4, ["5Arrows"] = 5, ["5ArrowsGray"] = 5,
        ["5Rating"] = 5, ["5Quarters"] = 5,
    };

    private static S.IconSet IconSet(M.IconSet? set)
    {
        var name = set?.Name is { Length: > 0 } n ? n : "3TrafficLights1";
        if (!IconCounts.TryGetValue(name, out var count))
        {
            throw new ArgumentException($"\"{name}\" is not an icon set ({string.Join(", ", IconCounts.Keys)}).");
        }
        var element = new S.IconSet { IconSetValue = new S.IconSetValues(name) };
        if (set?.Reverse == true) element.Reverse = true;
        if (set?.HideValue == true) element.ShowValue = false;
        // The first icon starts at the minimum; the others at the given points (default: equal percent bands).
        element.AppendChild(new S.ConditionalFormatValueObject { Type = S.ConditionalFormatValueObjectValues.Percent, Val = "0" });
        var points = set?.Points.ToList() ?? [];
        if (points.Count != 0 && points.Count != count - 1)
        {
            throw new ArgumentException($"Icon set \"{name}\" has {count} icons, so it takes {count - 1} thresholds; got {points.Count}.");
        }
        for (var i = 1; i < count; i++)
        {
            element.AppendChild(points.Count > 0
                ? Point(points[i - 1], "percent")
                : new S.ConditionalFormatValueObject { Type = S.ConditionalFormatValueObjectValues.Percent, Val = Math.Round(100.0 * i / count).ToString(CultureInfo.InvariantCulture) });
        }
        return element;
    }

    // ------------------------------------------------------------------ validation

    internal static S.DataValidation Validation(M.DataValidation v)
    {
        if (v.Ranges.Count == 0)
        {
            throw new ArgumentException("A data validation needs ranges.");
        }
        var type = Enums.Check(new S.DataValidationValues(v.Type.Length > 0 ? v.Type : "none"), "validation type");
        var dv = new S.DataValidation
        {
            Type = type,
            SequenceOfReferences = new ListValue<StringValue> { InnerText = string.Join(' ', v.Ranges.Select(r => CellRef.Relative(r))) },
            ShowErrorMessage = true,
        };
        if (v.Operator.Length > 0) dv.Operator = Enums.Check(new S.DataValidationOperatorValues(v.Operator), "validation operator");
        if (v.AllowBlank) dv.AllowBlank = true;
        // In the file, showDropDown="1" hides the in-cell list.
        if (v.HideDropdown) dv.ShowDropDown = true;
        if (v.ErrorStyle.Length > 0) dv.ErrorStyle = Enums.Check(new S.DataValidationErrorStyleValues(v.ErrorStyle), "validation error style");
        if (v.ErrorTitle.Length > 0) dv.ErrorTitle = v.ErrorTitle;
        if (v.Error.Length > 0) dv.Error = v.Error;
        if (v.PromptTitle.Length > 0 || v.Prompt.Length > 0)
        {
            dv.ShowInputMessage = true;
            if (v.PromptTitle.Length > 0) dv.PromptTitle = v.PromptTitle;
            if (v.Prompt.Length > 0) dv.Prompt = v.Prompt;
        }
        if (v.Type is not ("none" or "") && v.Formula1.Length == 0)
        {
            throw new ArgumentException($"A \"{v.Type}\" validation needs formula1 (the allowed value, list or bound).");
        }
        if (v.Type == "list" && v.Formula1.StartsWith('"') && v.Formula1.Length > 257)
        {
            throw new ArgumentException("A typed-in list can be at most 255 characters; put the items in cells and refer to them.");
        }
        if (v.Formula1.Length > 0) dv.AppendChild(new S.Formula1(v.Formula1.TrimStart('=')));
        if (v.Formula2.Length > 0) dv.AppendChild(new S.Formula2(v.Formula2.TrimStart('=')));
        return dv;
    }

    // ------------------------------------------------------------------ links and notes

    internal static S.Hyperlinks? Hyperlinks(WorksheetPart part, List<M.CellRow> rows)
    {
        var links = new S.Hyperlinks();
        foreach (var row in rows)
        {
            foreach (var cell in row.Cells.Where(c => c.Hyperlink.Length > 0))
            {
                var at = CellRef.Address(row.Index, cell.Column);
                var link = new S.Hyperlink { Reference = at };
                if (cell.Hyperlink.StartsWith('#'))
                {
                    link.Location = cell.Hyperlink[1..];
                }
                else if (Uri.TryCreate(cell.Hyperlink, UriKind.Absolute, out var uri))
                {
                    link.Id = part.AddHyperlinkRelationship(uri, true).Id;
                }
                else
                {
                    throw new ArgumentException($"Cell {at}: \"{cell.Hyperlink}\" is not an absolute URL or a \"#Sheet!A1\" location.");
                }
                links.AppendChild(link);
            }
        }
        return links.HasChildren ? links : null;
    }

    /// <summary>Notes are a comments part plus the legacy VML drawing Excel uses to show them.</summary>
    internal static S.LegacyDrawing Notes(WorksheetPart part, List<(uint Row, M.Cell Cell)> notes, int sheetIndex)
    {
        var commentsPart = part.AddNewPart<WorksheetCommentsPart>();
        var list = new S.CommentList();
        foreach (var (row, cell) in notes)
        {
            list.AppendChild(new S.Comment(new S.CommentText(new S.Run(new S.Text(cell.Note) { Space = SpaceProcessingModeValues.Preserve })))
            {
                Reference = CellRef.Address(row, cell.Column),
                AuthorId = 0,
            });
        }
        commentsPart.Comments = new S.Comments(new S.Authors(new S.Author("Artiwright")), list);

        var vmlPart = part.AddNewPart<VmlDrawingPart>();
        // Each sheet's VML shapes get their own id block.
        var block = (uint)sheetIndex + 1;
        var xml = new StringBuilder();
        xml.Append("<xml xmlns:v=\"urn:schemas-microsoft-com:vml\" xmlns:o=\"urn:schemas-microsoft-com:office:office\" xmlns:x=\"urn:schemas-microsoft-com:office:excel\">");
        xml.Append(CultureInfo.InvariantCulture, $"<o:shapelayout v:ext=\"edit\"><o:idmap v:ext=\"edit\" data=\"{block}\"/></o:shapelayout>");
        xml.Append("<v:shapetype id=\"_x0000_t202\" coordsize=\"21600,21600\" o:spt=\"202\" path=\"m,l,21600r21600,l21600,xe\">");
        xml.Append("<v:stroke joinstyle=\"miter\"/><v:path gradientshapeok=\"t\" o:connecttype=\"rect\"/></v:shapetype>");
        var n = 0;
        foreach (var (row, cell) in notes)
        {
            var id = block * 1024 + (uint)++n;
            xml.Append(CultureInfo.InvariantCulture, $"<v:shape id=\"_x0000_s{id}\" type=\"#_x0000_t202\" ");
            xml.Append("style=\"position:absolute;margin-left:59.25pt;margin-top:1.5pt;width:108pt;height:59.25pt;z-index:1;visibility:hidden\" ");
            xml.Append("fillcolor=\"#ffffe1\" o:insetmode=\"auto\"><v:fill color2=\"#ffffe1\"/><v:shadow on=\"t\" color=\"black\" obscured=\"t\"/>");
            xml.Append("<v:path o:connecttype=\"none\"/><v:textbox style=\"mso-direction-alt:auto\"><div style=\"text-align:left\"></div></v:textbox>");
            xml.Append("<x:ClientData ObjectType=\"Note\"><x:MoveWithCells/><x:SizeWithCells/>");
            xml.Append(CultureInfo.InvariantCulture, $"<x:Anchor>{cell.Column + 1}, 15, {row}, 2, {cell.Column + 3}, 15, {row + 4}, 16</x:Anchor>");
            xml.Append(CultureInfo.InvariantCulture, $"<x:AutoFill>False</x:AutoFill><x:Row>{row}</x:Row><x:Column>{cell.Column}</x:Column></x:ClientData></v:shape>");
        }
        xml.Append("</xml>");
        using (var stream = new MemoryStream(Encoding.UTF8.GetBytes(xml.ToString())))
        {
            vmlPart.FeedData(stream);
        }
        return new S.LegacyDrawing { Id = part.GetIdOfPart(vmlPart) };
    }

    // ------------------------------------------------------------------ tables

    internal static S.Table Table(M.SheetTable t, List<M.CellRow> rows, uint id)
    {
        if (t.Name.Length == 0 || t.Name.Any(char.IsWhiteSpace) || !(char.IsLetter(t.Name[0]) || t.Name[0] == '_'))
        {
            throw new ArgumentException($"Table name \"{t.Name}\" must start with a letter or underscore and have no spaces.");
        }
        var area = CellRef.ParseRange(t.Range);
        var header = !t.HasHeaderRow || t.HeaderRow;
        var width = area.Column2 - area.Column1 + 1;
        if (t.Columns.Count != width)
        {
            throw new ArgumentException($"Table \"{t.Name}\" spans {width} columns but lists {t.Columns.Count}.");
        }
        var minRows = (header ? 1u : 0u) + (t.TotalsRow ? 1u : 0u) + 1;
        if (area.Row2 - area.Row1 + 1 < minRows)
        {
            throw new ArgumentException($"Table \"{t.Name}\" needs at least one data row.");
        }
        var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        for (var i = 0; i < t.Columns.Count; i++)
        {
            var name = t.Columns[i].Name;
            if (name.Length == 0 || !names.Add(name))
            {
                throw new ArgumentException($"Table \"{t.Name}\" column {i + 1} needs a unique, non-empty name.");
            }
            if (header)
            {
                var cell = rows.FirstOrDefault(r => r.Index == area.Row1)?.Cells.FirstOrDefault(c => c.Column == area.Column1 + i);
                if (cell is null || cell.ValueCase != M.Cell.ValueOneofCase.Text || cell.Text != name)
                {
                    throw new ArgumentException($"Table \"{t.Name}\": the header cell {CellRef.Address(area.Row1, area.Column1 + (uint)i)} must hold the column name \"{name}\".");
                }
            }
        }

        var table = new S.Table
        {
            Id = id,
            Name = t.Name,
            DisplayName = t.Name,
            Reference = CellRef.Range(area.Row1, area.Column1, area.Row2, area.Column2),
        };
        if (!header) table.HeaderRowCount = 0;
        if (t.TotalsRow) table.TotalsRowCount = 1;
        if (header && (!t.HasAutoFilter || t.AutoFilter))
        {
            var lastData = t.TotalsRow ? area.Row2 - 1 : area.Row2;
            table.AppendChild(new S.AutoFilter { Reference = CellRef.Range(area.Row1, area.Column1, lastData, area.Column2) });
        }
        var columns = new S.TableColumns { Count = (uint)t.Columns.Count };
        var totalsRow = t.TotalsRow ? rows.FirstOrDefault(r => r.Index == area.Row2) : null;
        for (var i = 0; i < t.Columns.Count; i++)
        {
            var c = t.Columns[i].Clone();
            // A totals-row cell the column doesn't declare must be declared, or Excel repairs the file:
            // a formula becomes a custom total, text becomes the label.
            var totalCell = totalsRow?.Cells.FirstOrDefault(x => x.Column == area.Column1 + i);
            if (totalCell is not null && c.TotalsFunction.Length == 0)
            {
                if (totalCell.Formula.Length > 0)
                {
                    c.TotalsFunction = "custom";
                    c.TotalsFormula = totalCell.Formula;
                }
                else if (totalCell.ValueCase == M.Cell.ValueOneofCase.Text && c.TotalsLabel.Length == 0)
                {
                    c.TotalsLabel = totalCell.Text;
                }
            }
            var column = new S.TableColumn { Id = (uint)(i + 1), Name = c.Name };
            if (c.TotalsLabel.Length > 0) column.TotalsRowLabel = c.TotalsLabel;
            if (c.TotalsFunction.Length > 0)
            {
                column.TotalsRowFunction = Enums.Check(new S.TotalsRowFunctionValues(c.TotalsFunction), "totals function");
            }
            if (c.Formula.Length > 0) column.AppendChild(new S.CalculatedColumnFormula(c.Formula.TrimStart('=')));
            if (c.TotalsFunction == "custom")
            {
                if (c.TotalsFormula.Length == 0)
                {
                    throw new ArgumentException($"Table \"{t.Name}\" column \"{c.Name}\": a custom total needs a formula.");
                }
                column.AppendChild(new S.TotalsRowFormula(c.TotalsFormula.TrimStart('=')));
            }
            columns.AppendChild(column);
        }
        table.AppendChild(columns);
        table.AppendChild(new S.TableStyleInfo
        {
            Name = t.Style.Length > 0 ? t.Style : null,
            ShowFirstColumn = t.FirstColumn,
            ShowLastColumn = t.LastColumn,
            ShowRowStripes = t.RowStripes,
            ShowColumnStripes = t.ColumnStripes,
        });
        return table;
    }
}
