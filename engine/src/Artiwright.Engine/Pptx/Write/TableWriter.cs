using DocumentFormat.OpenXml;
using Artiwright.Engine.Common;
using A = DocumentFormat.OpenXml.Drawing;
using M = Artiwright.Model.V1;
using P = DocumentFormat.OpenXml.Presentation;

namespace Artiwright.Engine.Pptx.Write;

/// <summary>Writes native tables as p:graphicFrame / a:tbl.</summary>
internal static class TableWriter
{
    private const string TableUri = "http://schemas.openxmlformats.org/drawingml/2006/table";

    /// <summary>"No Style, No Grid": formatting comes from the cells, so every app renders the same.</summary>
    public const string NoStyleNoGrid = "{2D5ABB26-0587-4C30-8999-92F81FD0307C}";

    public static P.GraphicFrame Write(M.Element element, uint shapeId, TextBodyWriter text)
    {
        var table = element.Table;
        Validate(table);
        var frame = element.Frame ?? new M.Rect();

        var nvProps = new P.NonVisualDrawingProperties
        {
            Id = shapeId,
            Name = string.IsNullOrWhiteSpace(element.Name) ? $"Table {shapeId}" : element.Name,
        };
        if (element.Description.Length > 0)
        {
            nvProps.Description = element.Description;
        }

        return new P.GraphicFrame(
            new P.NonVisualGraphicFrameProperties(
                nvProps,
                new P.NonVisualGraphicFrameDrawingProperties(new A.GraphicFrameLocks { NoGrouping = true }),
                new P.ApplicationNonVisualDrawingProperties()),
            new P.Transform(new A.Offset { X = frame.X, Y = frame.Y }, new A.Extents { Cx = Math.Max(0, frame.Width), Cy = Math.Max(0, frame.Height) }),
            new A.Graphic(new A.GraphicData(TableElement(table, text)) { Uri = TableUri }));
    }

    public static A.Table TableElement(M.Table table, TextBodyWriter text)
    {
        var flags = table.Flags ?? new M.TableFlags();
        var props = new A.TableProperties
        {
            FirstRow = flags.FirstRow,
            FirstColumn = flags.FirstColumn,
            LastRow = flags.LastRow,
            LastColumn = flags.LastColumn,
            BandRow = flags.BandRows,
            BandColumn = flags.BandColumns,
        };
        props.AppendChild(new A.TableStyleId(table.StyleId.Length > 0 ? table.StyleId : NoStyleNoGrid));

        var grid = new A.TableGrid(table.ColumnWidths.Select(w => new A.GridColumn { Width = Math.Max(0, w) }));
        var result = new A.Table(props, grid);
        foreach (var row in table.Rows)
        {
            var tr = new A.TableRow { Height = Math.Max(0, row.Height) };
            foreach (var cell in row.Cells)
            {
                tr.AppendChild(Cell(cell, text));
            }
            result.AppendChild(tr);
        }
        return result;
    }

    private static A.TableCell Cell(M.TableCell cell, TextBodyWriter text)
    {
        var tc = new A.TableCell(text.CellBody(cell.Text));
        if (cell.GridSpan > 1) tc.GridSpan = cell.GridSpan;
        if (cell.RowSpan > 1) tc.RowSpan = cell.RowSpan;
        if (cell.HMerge) tc.HorizontalMerge = true;
        if (cell.VMerge) tc.VerticalMerge = true;
        tc.AppendChild(CellProperties(cell));
        return tc;
    }

    /// <summary>A cell's a:tcPr: margins, anchor, borders and fill.</summary>
    public static A.TableCellProperties CellProperties(M.TableCell cell)
    {
        var tcPr = new A.TableCellProperties();
        if (cell.HasMarginLeft) tcPr.LeftMargin = Emu32(cell.MarginLeft);
        if (cell.HasMarginRight) tcPr.RightMargin = Emu32(cell.MarginRight);
        if (cell.HasMarginTop) tcPr.TopMargin = Emu32(cell.MarginTop);
        if (cell.HasMarginBottom) tcPr.BottomMargin = Emu32(cell.MarginBottom);
        tcPr.Anchor = cell.Anchor switch
        {
            M.VerticalAnchor.Top => A.TextAnchoringTypeValues.Top,
            M.VerticalAnchor.Middle => A.TextAnchoringTypeValues.Center,
            M.VerticalAnchor.Bottom => A.TextAnchoringTypeValues.Bottom,
            _ => null,
        };

        // CT_TableCellProperties child order: lnL, lnR, lnT, lnB, …, fill.
        if (cell.Borders is { } b)
        {
            AppendBorder(tcPr, new A.LeftBorderLineProperties(), b.Left);
            AppendBorder(tcPr, new A.RightBorderLineProperties(), b.Right);
            AppendBorder(tcPr, new A.TopBorderLineProperties(), b.Top);
            AppendBorder(tcPr, new A.BottomBorderLineProperties(), b.Bottom);
        }
        if (DrawingMapper.Fill(cell.Fill) is { } fill)
        {
            tcPr.AppendChild(fill);
        }
        return tcPr;
    }

    /// <summary>Copies a model line into one of the four cell border elements (same schema as a:ln).</summary>
    private static void AppendBorder<T>(A.TableCellProperties tcPr, T border, M.Line? line) where T : A.LinePropertiesType
    {
        if (DrawingMapper.Outline(line) is not { } outline)
        {
            return;
        }
        border.Width = outline.Width;
        border.CapType = outline.CapType;
        foreach (var child in outline.ChildElements)
        {
            border.AppendChild(child.CloneNode(true));
        }
        tcPr.AppendChild(border);
    }

    public static void Validate(M.Table table)
    {
        var columns = table.ColumnWidths.Count;
        if (columns == 0 || table.Rows.Count == 0)
        {
            throw new ArgumentException("A table needs at least one column width and one row.");
        }
        for (var r = 0; r < table.Rows.Count; r++)
        {
            if (table.Rows[r].Cells.Count != columns)
            {
                throw new ArgumentException($"Table row {r} has {table.Rows[r].Cells.Count} cells but the grid has {columns} columns. Covered merge cells must be present with hMerge/vMerge.");
            }
        }
    }

    private static int Emu32(long emu) => (int)Math.Clamp(emu, 0, 51_206_400);
}
