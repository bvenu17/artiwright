using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace Artiwright.Engine.Charts;

/// <summary>Builds the .xlsx embedded in a chart part, which PowerPoint opens for "Edit Data".</summary>
internal static class EmbeddedWorkbook
{
    public static byte[] Write(ChartData data)
    {
        using var stream = new MemoryStream();
        using (var doc = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook))
        {
            var workbook = doc.AddWorkbookPart();
            workbook.Workbook = new S.Workbook();
            var sheetPart = workbook.AddNewPart<WorksheetPart>();
            var rows = new SortedDictionary<int, S.Row>();
            foreach (var cell in data.Cells.OrderBy(c => c.Row).ThenBy(c => c.Column))
            {
                if (!rows.TryGetValue(cell.Row, out var row))
                {
                    row = new S.Row { RowIndex = (uint)cell.Row + 1 };
                    rows[cell.Row] = row;
                }
                var reference = $"{ChartData.Column(cell.Column)}{cell.Row + 1}";
                row.AppendChild(cell.Number is { } n
                    ? new S.Cell(new S.CellValue(ChartData.Number(n))) { CellReference = reference }
                    : new S.Cell(new S.InlineString(new S.Text(cell.Text ?? "") { Space = SpaceProcessingModeValues.Preserve }))
                    {
                        CellReference = reference,
                        DataType = S.CellValues.InlineString,
                    });
            }
            sheetPart.Worksheet = new S.Worksheet(new S.SheetData(rows.Values));
            workbook.Workbook.AppendChild(new S.Sheets(new S.Sheet
            {
                Name = ChartData.Sheet,
                SheetId = 1U,
                Id = workbook.GetIdOfPart(sheetPart),
            }));
        }
        return stream.ToArray();
    }
}
