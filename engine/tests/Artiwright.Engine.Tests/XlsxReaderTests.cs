using Google.Protobuf;
using Artiwright.Engine.Xlsx.Read;
using Artiwright.Engine.Xlsx.Write;
using Xunit.Abstractions;
using M = Artiwright.Model.V1;

namespace Artiwright.Engine.Tests;

public class XlsxReaderTests(ITestOutputHelper output)
{
    private static readonly JsonFormatter Json = new(JsonFormatter.Settings.Default.WithFormatDefaultValues(false));

    /// <summary>Every cell as "Sheet!A1 value | formula | style", the style resolved from the workbook's list.</summary>
    private static List<string> Cells(M.Workbook wb, Func<M.CellStyle, M.CellStyle> normalize) =>
        [.. wb.Sheets.SelectMany(s => s.Rows.SelectMany(r => r.Cells.Select(c =>
        {
            var style = normalize(wb.Styles.ElementAtOrDefault((int)c.Style) ?? new M.CellStyle());
            var value = c.ValueCase switch
            {
                M.Cell.ValueOneofCase.Number => c.Number.ToString(System.Globalization.CultureInfo.InvariantCulture),
                M.Cell.ValueOneofCase.Text => $"\"{c.Text}\"",
                M.Cell.ValueOneofCase.Boolean => c.Boolean ? "TRUE" : "FALSE",
                M.Cell.ValueOneofCase.Error => c.Error,
                _ => "",
            };
            return $"{s.Name}!{CellRef.Address(r.Index, c.Column)} {value} | {c.Formula} {c.ArrayRange} | {Json.Format(style)} | {c.Note} | {c.Hyperlink}";
        })))];

    /// <summary>What the writer adds to a style: the body font at 11 pt in Text 1.</summary>
    private static M.CellStyle WriterDefaults(M.CellStyle style)
    {
        var s = style.Clone();
        s.Font ??= new M.CellFont();
        if (!s.Font.HasSize) s.Font.Size = 11;
        s.Font.Color ??= new M.Color { Theme = M.ThemeColor.Dk1 };
        if (s.Font.Color.Theme == M.ThemeColor.Tx1) s.Font.Color.Theme = M.ThemeColor.Dk1;
        if (s.Font.Color.Theme == M.ThemeColor.Bg1) s.Font.Color.Theme = M.ThemeColor.Lt1;
        if (s.NumberFormat == "General") s.NumberFormat = "";
        return s;
    }

    private static M.CellStyle AsRead(M.CellStyle style)
    {
        var s = style.Clone();
        if (s.NumberFormat == "General") s.NumberFormat = "";
        return s;
    }

    [Fact]
    public void ReadsBackTheSampleWorkbook()
    {
        var model = XlsxWriterTests.Sample();
        var bytes = XlsxWriter.Write(new M.Document { Workbook = model }.ToByteArray());
        var read = XlsxReader.ReadWorkbook(bytes);

        Assert.Equal(model.Sheets.Select(s => s.Name), read.Sheets.Select(s => s.Name));
        // Cells that hold nothing are not read back.
        var empty = model.Clone();
        foreach (var row in empty.Sheets.SelectMany(s => s.Rows))
        {
            var keep = row.Cells.Where(c => c.ValueCase != M.Cell.ValueOneofCase.None || c.Formula.Length > 0 || c.Style != 0 || c.Note.Length > 0 || c.Hyperlink.Length > 0).ToList();
            row.Cells.Clear();
            row.Cells.AddRange(keep);
        }
        var (expected, actual) = (Cells(empty, WriterDefaults), Cells(read, AsRead));
        foreach (var d in expected.Except(actual)) output.WriteLine($"wrote {d}");
        foreach (var d in actual.Except(expected)) output.WriteLine($"read  {d}");
        Assert.Equal(expected, actual);

        for (var i = 0; i < model.Sheets.Count; i++)
        {
            var (m, r) = (model.Sheets[i], read.Sheets[i]);
            Assert.Equal(m.Merges, r.Merges);
            Assert.Equal(m.Tables.Select(t => (t.Name, t.Range, t.Columns.Count)), r.Tables.Select(t => (t.Name, t.Range, t.Columns.Count)));
            Assert.Equal(m.ConditionalFormats.Count, r.ConditionalFormats.Count);
            Assert.Equal(m.Validations.Count, r.Validations.Count);
            Assert.Equal(m.Drawings.Count, r.Drawings.Count);
            Assert.Equal(m.Freeze?.Rows ?? 0, r.Freeze?.Rows ?? 0);
            Assert.Equal(m.Freeze?.Columns ?? 0, r.Freeze?.Columns ?? 0);
            Assert.NotEmpty(r.Source);
        }
        Assert.Equal(model.Names.Select(n => n.Name), read.Names.Select(n => n.Name));
    }

    [Theory]
    [InlineData("B2*(1+$C$1)", 1, 0, "B3*(1+$C$1)")]
    [InlineData("SUM(Sales!E2:E7)/$B$9", 2, 1, "SUM(Sales!F4:F9)/$B$9")]
    [InlineData("IF(A1>0,\"A1\",'Q1 Plan'!B2)", 1, 1, "IF(B2>0,\"A1\",'Q1 Plan'!C3)")]
    [InlineData("SUM(Plan[Revenue])*Growth+LOG10(A2)", 3, 0, "SUM(Plan[Revenue])*Growth+LOG10(A5)")]
    [InlineData("A1-1", -1, 0, "#REF!-1")]
    public void ShiftsFormulasLikeExcelFill(string formula, int rows, int columns, string expected)
    {
        Assert.Equal(expected, FormulaShift.Shift(formula, rows, columns));
    }

    [Fact]
    public void ExpandsSharedFormulas()
    {
        var folder = Environment.GetEnvironmentVariable("ARTIWRIGHT_IMPORT_BOOKS");
        var path = folder is null ? null : Path.Combine(folder, "00-excel-made.xlsx");
        if (path is null || !File.Exists(path)) return;
        var model = XlsxReader.ReadWorkbook(File.ReadAllBytes(path)).Sheets.First(s => s.Name == "Model");
        string F(uint row, uint col) => model.Rows.First(r => r.Index == row).Cells.First(c => c.Column == col).Formula;
        Assert.Equal("B3*0.21", F(2, 2));
        Assert.Equal("B13*0.21", F(12, 2));
        Assert.Equal("B12*1.05", F(12, 1));
    }

    /// <summary>Real workbooks kept outside the repository: set ARTIWRIGHT_IMPORT_BOOKS to a folder.</summary>
    [Fact]
    public void ReadsRealWorldWorkbooks()
    {
        var folder = Environment.GetEnvironmentVariable("ARTIWRIGHT_IMPORT_BOOKS");
        if (folder is null || !Directory.Exists(folder)) return;
        foreach (var path in Directory.GetFiles(folder, "*.xlsx"))
        {
            var read = XlsxReader.ReadWorkbook(File.ReadAllBytes(path));
            var cells = read.Sheets.Sum(s => s.Rows.Sum(r => r.Cells.Count));
            var formulas = read.Sheets.Sum(s => s.Rows.Sum(r => r.Cells.Count(c => c.Formula.Length > 0)));
            output.WriteLine($"{Path.GetFileName(path)}: {read.Sheets.Count} sheets, {cells} cells, {formulas} formulas, {read.Styles.Count} styles");
        }
    }
}
