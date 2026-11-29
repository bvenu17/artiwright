using System.IO.Compression;
using DocumentFormat.OpenXml.Packaging;
using Google.Protobuf;
using Artiwright.Engine.Validation;
using Artiwright.Engine.Xlsx.Read;
using Artiwright.Engine.Xlsx.Update;
using Xunit.Abstractions;
using M = Artiwright.Model.V1;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace Artiwright.Engine.Tests;

public class XlsxUpdaterTests(ITestOutputHelper output)
{
    private static byte[] Sample() => XlsxWriterTests.Write(XlsxWriterTests.Sample());

    private static byte[] Update(byte[] source, M.Workbook model) =>
        XlsxUpdater.Update(source, new M.Document { Workbook = model }.ToByteArray());

    private static Dictionary<string, byte[]> Entries(byte[] zip)
    {
        using var archive = new ZipArchive(new MemoryStream(zip), ZipArchiveMode.Read);
        return archive.Entries.ToDictionary(e => e.FullName, e =>
        {
            using var s = e.Open();
            using var m = new MemoryStream();
            s.CopyTo(m);
            return m.ToArray();
        });
    }

    private static List<string> Changed(byte[] before, byte[] after)
    {
        var (a, b) = (Entries(before), Entries(after));
        return [.. a.Keys.Union(b.Keys).Where(k => !a.TryGetValue(k, out var x) || !b.TryGetValue(k, out var y) || !x.AsSpan().SequenceEqual(y)).Order()];
    }

    /// <summary>No validator issues beyond those the source already had.</summary>
    private void Valid(byte[] file, byte[] source)
    {
        static string Key(ValidationIssue i) => $"{i.Code} {i.Part} {i.Path}";
        var before = PackageValidator.Validate(source, DocumentKind.Spreadsheet).Issues.Select(Key).ToHashSet();
        var added = PackageValidator.Validate(file, DocumentKind.Spreadsheet).Issues.Where(i => !before.Contains(Key(i))).ToList();
        foreach (var i in added) output.WriteLine($"{i.Code} {i.Part} {i.Path}: {i.Message}");
        Assert.Empty(added);
    }

    private static M.Cell? At(M.Workbook wb, string sheet, string address)
    {
        var (row, column) = Xlsx.Write.CellRef.Parse(address);
        return wb.Sheets.First(s => s.Name == sheet).Rows.FirstOrDefault(r => r.Index == row)?.Cells.FirstOrDefault(c => c.Column == column);
    }

    private static M.Cell Put(M.Workbook wb, string sheet, string address)
    {
        var (row, column) = Xlsx.Write.CellRef.Parse(address);
        var ws = wb.Sheets.First(s => s.Name == sheet);
        var r = ws.Rows.FirstOrDefault(x => x.Index == row);
        if (r is null)
        {
            r = new M.CellRow { Index = row };
            ws.Rows.Add(r);
        }
        var cell = r.Cells.FirstOrDefault(c => c.Column == column);
        if (cell is null)
        {
            cell = new M.Cell { Column = column };
            r.Cells.Add(cell);
        }
        return cell;
    }

    [Fact]
    public void LeavesAnUneditedWorkbookAsItWas()
    {
        var source = Sample();
        var updated = Update(source, XlsxReader.ReadWorkbook(source));
        Assert.Empty(Changed(source, updated));
    }

    [Fact]
    public void WritesAThemeChosenAfterOpening()
    {
        var source = Sample();
        var model = XlsxReader.ReadWorkbook(source);
        model.Theme.Name = "Spruce";
        model.Theme.Colors.Accent1 = "0F6E56";
        var updated = Update(source, model);
        Assert.Equal(["xl/theme/theme1.xml"], Changed(source, updated));
        using var doc = SpreadsheetDocument.Open(new MemoryStream(updated), false);
        var scheme = doc.WorkbookPart!.ThemePart!.Theme!.ThemeElements!.ColorScheme!;
        Assert.Equal("0F6E56", scheme.Accent1Color!.RgbColorModelHex!.Val!.Value);
        Assert.Equal("0F6E56", XlsxReader.ReadWorkbook(updated).Theme.Colors.Accent1);
        Valid(updated, source);
    }

    [Fact]
    public void EditsCellsInPlace()
    {
        var source = Sample();
        var model = XlsxReader.ReadWorkbook(source);
        Put(model, "Inputs", "B2").Number = 0.1;
        Put(model, "Inputs", "A6").Text = "Owner";
        Put(model, "Inputs", "B6").Text = "Finance  ";
        Put(model, "Model", "D3").Formula = "B3*Margin*0.9";
        // A look the file does not have yet, and one it has.
        var red = model.Styles[0].Clone();
        red.Font = new M.CellFont { Bold = true, Color = new M.Color { Rgb = "C00000" } };
        model.Styles.Add(red);
        Put(model, "Inputs", "A2").Style = (uint)(model.Styles.Count - 1);
        Put(model, "Inputs", "A3").Style = At(model, "Inputs", "B2")!.Style;
        var gone = model.Sheets.First(s => s.Name == "Inputs").Rows.First(r => r.Index == 3);
        gone.Cells.Remove(gone.Cells.First(c => c.Column == 0));

        var updated = Update(source, model);
        Valid(updated, source);
        Save(updated, "sample-cells.xlsx");
        var changed = Changed(source, updated);
        output.WriteLine(string.Join("\n", changed));
        Assert.DoesNotContain("xl/drawings/drawing1.xml", changed);
        Assert.DoesNotContain(changed, p => p.StartsWith("xl/tables/", StringComparison.Ordinal));

        var read = XlsxReader.ReadWorkbook(updated);
        Assert.Equal(0.1, At(read, "Inputs", "B2")!.Number);
        Assert.Equal("Owner", At(read, "Inputs", "A6")!.Text);
        Assert.Equal("Finance  ", At(read, "Inputs", "B6")!.Text);
        Assert.Equal("B3*Margin*0.9", At(read, "Model", "D3")!.Formula);
        Assert.Equal("B4*Margin", At(read, "Model", "D4")!.Formula);
        Assert.Null(At(read, "Inputs", "A4"));
        Assert.Equal("C00000", read.Styles[(int)At(read, "Inputs", "A2")!.Style].Font.Color.Rgb);
        Assert.Equal(read.Styles[(int)At(read, "Inputs", "B2")!.Style], read.Styles[(int)At(read, "Inputs", "A3")!.Style]);
        // Untouched cells keep their exact format index.
        Assert.Equal(At(XlsxReader.ReadWorkbook(source), "Model", "B2")!.Style, At(read, "Model", "B2")!.Style);

        using var doc = SpreadsheetDocument.Open(new MemoryStream(updated), false);
        Assert.True(doc.WorkbookPart!.Workbook!.CalculationProperties?.FullCalculationOnLoad?.Value);
        Assert.Null(doc.WorkbookPart.CalculationChainPart);
    }

    [Fact]
    public void ChangesFormatsWithoutRecalculating()
    {
        var source = Sample();
        var model = XlsxReader.ReadWorkbook(source);
        var pct = model.Styles[(int)At(model, "Model", "C3")!.Style].Clone();
        pct.NumberFormat = "0.00%";
        model.Styles.Add(pct);
        Put(model, "Model", "C3").Style = (uint)(model.Styles.Count - 1);

        var updated = Update(source, model);
        Valid(updated, source);
        Save(updated, "sample-format.xlsx");
        Assert.Equal(["xl/styles.xml", "xl/worksheets/sheet2.xml"], Changed(source, updated));
        Assert.Equal("0.00%", XlsxReader.ReadWorkbook(updated) is var read ? read.Styles[(int)At(read, "Model", "C3")!.Style].NumberFormat : "");
    }

    [Fact]
    public void EditsSheetSections()
    {
        var source = Sample();
        var model = XlsxReader.ReadWorkbook(source);
        var inputs = model.Sheets.First(s => s.Name == "Inputs");
        inputs.Columns[0].Width = 30;
        inputs.Merges.Add("A8:C8");
        inputs.Freeze = new M.FreezePanes { Rows = 1 };
        inputs.TabColor = new M.Color { Rgb = "00B050" };
        Put(model, "Inputs", "A8").Text = "Notes";
        Put(model, "Inputs", "A8").Note = "Merged across three columns.";
        Put(model, "Inputs", "B4").Hyperlink = "https://example.com/plan";
        var plan = model.Sheets.First(s => s.Name == "Model").Tables[0];
        plan.Style = "TableStyleMedium9";

        var updated = Update(source, model);
        Valid(updated, source);
        Save(updated, "sample-sections.xlsx");
        var read = XlsxReader.ReadWorkbook(updated);
        var r = read.Sheets.First(s => s.Name == "Inputs");
        Assert.Equal(30, r.Columns[0].Width);
        Assert.Contains("A8:C8", r.Merges);
        Assert.Equal(1u, r.Freeze.Rows);
        Assert.Equal("00B050", r.TabColor.Rgb);
        Assert.Equal("Merged across three columns.", At(read, "Inputs", "A8")!.Note);
        Assert.Equal("https://example.com/plan", At(read, "Inputs", "B4")!.Hyperlink);
        Assert.Equal("TableStyleMedium9", read.Sheets.First(s => s.Name == "Model").Tables[0].Style);
        // The other sheet's note is still there.
        Assert.NotEmpty(At(read, "Model", "A2")!.Note);
    }

    [Fact]
    public void AddsRemovesRenamesAndReordersSheets()
    {
        var source = Sample();
        var model = XlsxReader.ReadWorkbook(source);
        var summary = new M.Worksheet { CreationId = "summary", Name = "Summary" };
        summary.Rows.Add(new M.CellRow { Index = 0, Cells = { new M.Cell { Column = 0, Text = "Region" }, new M.Cell { Column = 1, Text = "Revenue" } } });
        summary.Rows.Add(new M.CellRow { Index = 1, Cells = { new M.Cell { Column = 0, Text = "North" }, new M.Cell { Column = 1, Number = 12, Style = 2 } } });
        summary.Rows.Add(new M.CellRow { Index = 2, Cells = { new M.Cell { Column = 0, Text = "South" }, new M.Cell { Column = 1, Number = 9, Style = 2 } } });
        summary.Rows.Add(new M.CellRow { Index = 3, Cells = { new M.Cell { Column = 0, Text = "Total" }, new M.Cell { Column = 1, Formula = "SUM(B2:B3)", Number = 21, Style = 2 } } });
        var table = new M.SheetTable { Name = "Regions", Range = "A1:B3", Style = "TableStyleLight9", RowStripes = true };
        table.Columns.Add(new M.TableColumn { Name = "Region" });
        table.Columns.Add(new M.TableColumn { Name = "Revenue" });
        summary.Tables.Add(table);
        model.Sheets.Insert(0, summary);
        // A rename, with the model's formulas and names following it (as the SDK does).
        model.Sheets.First(s => s.Name == "Inputs").Name = "Assumptions";
        foreach (var cell in model.Sheets.SelectMany(s => s.Rows).SelectMany(r => r.Cells).Where(c => c.Formula.Length > 0))
            cell.Formula = FormulaShift.RenameSheet(cell.Formula, "Inputs", "Assumptions");
        foreach (var n in model.Names) n.RefersTo = FormulaShift.RenameSheet(n.RefersTo, "Inputs", "Assumptions");
        model.ActiveSheet = 0;
        model.Names.Add(new M.DefinedName { Name = "Total", RefersTo = "Summary!$B$4" });

        var updated = Update(source, model);
        Valid(updated, source);
        Save(updated, "sample-sheets.xlsx");
        var read = XlsxReader.ReadWorkbook(updated);
        Assert.Equal(["Summary", "Assumptions", "Model"], read.Sheets.Select(s => s.Name));
        Assert.Equal(0u, read.ActiveSheet);
        Assert.Equal("SUM(B2:B3)", At(read, "Summary", "B4")!.Formula);
        Assert.Equal(model.Styles[2].NumberFormat, read.Styles[(int)At(read, "Summary", "B2")!.Style].NumberFormat);
        Assert.Equal("Regions", read.Sheets[0].Tables.Single().Name);
        Assert.Equal(["Margin", "Growth", "Total"], read.Names.Select(n => n.Name));
        Assert.Equal("Assumptions!$B$3", read.Names[0].RefersTo);
        Assert.Equal("B3*(1+Assumptions!$B$2)", At(read, "Model", "B4")!.Formula);

        // Removing a sheet drops its part.
        var fewer = XlsxReader.ReadWorkbook(updated);
        fewer.Sheets.RemoveAt(0);
        fewer.Names.RemoveAt(2);
        fewer.ActiveSheet = 1;
        var smaller = Update(updated, fewer);
        Valid(smaller, updated);
        Save(smaller, "sample-fewer-sheets.xlsx");
        var back = XlsxReader.ReadWorkbook(smaller);
        Assert.Equal(["Assumptions", "Model"], back.Sheets.Select(s => s.Name));
        Assert.Equal(1u, back.ActiveSheet);
        using var doc = SpreadsheetDocument.Open(new MemoryStream(smaller), false);
        Assert.Equal(2, doc.WorkbookPart!.WorksheetParts.Count());
    }

    [Fact]
    public void AddsAChartNextToTheOnesItKeeps()
    {
        var source = Sample();
        var model = XlsxReader.ReadWorkbook(source);
        var inputs = model.Sheets.First(s => s.Name == "Inputs");
        var model2 = model.Sheets.First(s => s.Name == "Model");
        var chart = model2.Drawings.First(d => d.Chart is not null).Clone();
        chart.CreationId = "chart2";
        chart.Name = "Copy";
        chart.From = new M.CellAnchor { Row = 26, Column = 0 };
        chart.To = new M.CellAnchor { Row = 40, Column = 6 };
        model2.Drawings.Add(chart);
        var onInputs = chart.Clone();
        onInputs.CreationId = "chart3";
        inputs.Drawings.Add(onInputs);

        var updated = Update(source, model);
        Valid(updated, source);
        Save(updated, "sample-charts.xlsx");
        var read = XlsxReader.ReadWorkbook(updated);
        Assert.Equal(3, read.Sheets.First(s => s.Name == "Model").Drawings.Count);
        Assert.Single(read.Sheets.First(s => s.Name == "Inputs").Drawings);
    }

    [Fact]
    public void ChartsInTheFileFollowARenamedSheet()
    {
        var source = Sample();
        var model = XlsxReader.ReadWorkbook(source);
        model.Sheets.First(s => s.Name == "Model").Name = "Plan 2027";
        foreach (var cell in model.Sheets.SelectMany(s => s.Rows).SelectMany(r => r.Cells).Where(c => c.Formula.Length > 0))
            cell.Formula = FormulaShift.RenameSheet(cell.Formula, "Model", "Plan 2027");

        var updated = Update(source, model);
        Valid(updated, source);
        Save(updated, "sample-renamed.xlsx");
        var chart = System.Text.Encoding.UTF8.GetString(Entries(updated).First(e => e.Key.Contains("charts/chart", StringComparison.Ordinal)).Value);
        Assert.Contains("'Plan 2027'!$B$2:$B$5", chart);
        Assert.DoesNotContain("Model!", chart);
    }

    [Theory]
    [InlineData("SUM(Inputs!B2:B5)*inputs!$C$1", "Inputs", "Q1 Plan", "SUM('Q1 Plan'!B2:B5)*'Q1 Plan'!$C$1")]
    [InlineData("'Q1 Plan'!A1+Other!A1+MyInputs!A1", "Q1 Plan", "Plan", "Plan!A1+Other!A1+MyInputs!A1")]
    [InlineData("IF(A1>0,\"Inputs!A1\",Growth)", "Inputs", "X", "IF(A1>0,\"Inputs!A1\",Growth)")]
    public void RenamesSheetsInFormulas(string formula, string from, string to, string expected)
    {
        Assert.Equal(expected, FormulaShift.RenameSheet(formula, from, to));
    }

    /// <summary>A shared formula group: editing one member writes the whole group out cell by cell.</summary>
    [Fact]
    public void UnsharesAnEditedFormulaGroup()
    {
        var folder = Environment.GetEnvironmentVariable("ARTIWRIGHT_IMPORT_BOOKS");
        var path = folder is null ? null : Path.Combine(folder, "00-excel-made.xlsx");
        if (path is null || !File.Exists(path)) return;
        var source = File.ReadAllBytes(path);
        var model = XlsxReader.ReadWorkbook(source);
        var before = model.Sheets.First(s => s.Name == "Model").Rows.SelectMany(r => r.Cells.Select(c => (r.Index, c.Column, c.Formula))).ToList();
        Put(model, "Model", "C6").Formula = "B6*0.25";

        var updated = Update(source, model);
        Valid(updated, source);
        Save(updated, "00-excel-made-edited.xlsx");
        var read = XlsxReader.ReadWorkbook(updated);
        var after = read.Sheets.First(s => s.Name == "Model").Rows.SelectMany(r => r.Cells.Select(c => (r.Index, c.Column, c.Formula))).ToList();
        Assert.Equal(before.Select(x => x.Index == 5 && x.Column == 2 ? (x.Index, x.Column, "B6*0.25") : x), after);
    }

    /// <summary>Real workbooks kept outside the repository: each takes a round trip and an edit.</summary>
    [Fact]
    public void EditsRealWorldWorkbooks()
    {
        var folder = Environment.GetEnvironmentVariable("ARTIWRIGHT_IMPORT_BOOKS");
        if (folder is null || !Directory.Exists(folder)) return;
        foreach (var path in Directory.GetFiles(folder, "*.xlsx"))
        {
            var source = File.ReadAllBytes(path);
            var model = XlsxReader.ReadWorkbook(source);
            Assert.Empty(Changed(source, Update(source, model)));

            var first = model.Sheets[0];
            var row = first.Rows.Count == 0 ? 0 : first.Rows.Max(r => r.Index) + 2;
            Put(model, first.Name, Xlsx.Write.CellRef.Address(row, 0)).Text = "Edited by Artiwright";
            Put(model, first.Name, Xlsx.Write.CellRef.Address(row, 1)).Number = 42;
            var updated = Update(source, model);
            Valid(updated, source);
            Save(updated, Path.GetFileNameWithoutExtension(path) + "-edited.xlsx");
            var read = XlsxReader.ReadWorkbook(updated);
            Assert.Equal("Edited by Artiwright", At(read, first.Name, Xlsx.Write.CellRef.Address(row, 0))!.Text);
            output.WriteLine($"{Path.GetFileName(path)}: {string.Join(", ", Changed(source, updated))}");
        }
    }

    private static void Save(byte[] file, string name)
    {
        var folder = Environment.GetEnvironmentVariable("ARTIWRIGHT_IMPORT_OUT");
        if (folder is null) return;
        Directory.CreateDirectory(folder);
        File.WriteAllBytes(Path.Combine(folder, name), file);
    }
}
