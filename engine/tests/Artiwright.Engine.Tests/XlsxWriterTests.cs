using DocumentFormat.OpenXml.Packaging;
using Google.Protobuf;
using Artiwright.Engine.Validation;
using Artiwright.Engine.Xlsx.Write;
using Xunit;
using M = Artiwright.Model.V1;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace Artiwright.Engine.Tests;

public class XlsxWriterTests
{
    // A 1x1 transparent PNG.
    private static readonly byte[] Png = Convert.FromBase64String(
        "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==");

    private static M.Cell Text(uint column, string text, uint style = 0) => new() { Column = column, Text = text, Style = style };

    private static M.Cell Number(uint column, double value, uint style = 0) => new() { Column = column, Number = value, Style = style };

    private static M.Cell Formula(uint column, string formula, double cached, uint style = 0) =>
        new() { Column = column, Formula = formula, Number = cached, Style = style };

    private static M.CellRow Row(uint index, params M.Cell[] cells)
    {
        var row = new M.CellRow { Index = index };
        row.Cells.AddRange(cells);
        return row;
    }

    /// <summary>A small operating model that uses every feature the writer supports.</summary>
    public static M.Workbook Sample()
    {
        var wb = new M.Workbook();
        wb.Styles.Add(new M.CellStyle());
        // 1: header
        wb.Styles.Add(new M.CellStyle
        {
            Font = new M.CellFont { Bold = true, Color = new M.Color { Theme = M.ThemeColor.Lt1 } },
            Fill = new M.CellFill { Pattern = "solid", Foreground = new M.Color { Theme = M.ThemeColor.Accent1 } },
            Alignment = new M.CellAlignment { Horizontal = "center", Vertical = "center", Wrap = true },
            Borders = new M.StyleBorders { Bottom = new M.BorderEdge { Style = "medium", Color = new M.Color { Rgb = "1F2A44" } } },
        });
        // 2: currency, 3: percent, 4: date, 5: input (blue text, light fill), 6: title
        wb.Styles.Add(new M.CellStyle { NumberFormat = "$#,##0.0,,\"M\"" });
        wb.Styles.Add(new M.CellStyle { NumberFormat = "0.0%" });
        wb.Styles.Add(new M.CellStyle { NumberFormat = "yyyy-mm-dd" });
        wb.Styles.Add(new M.CellStyle
        {
            NumberFormat = "0.0%",
            Font = new M.CellFont { Color = new M.Color { Rgb = "0000FF" } },
            Fill = new M.CellFill { Pattern = "solid", Foreground = new M.Color { Theme = M.ThemeColor.Accent1, LumMod = 20000, LumOff = 80000 } },
            Locked = false,
        });
        wb.Styles.Add(new M.CellStyle { Font = new M.CellFont { Size = 16, Bold = true, Name = "Aptos Display" } });

        var inputs = new M.Worksheet { CreationId = "inputs", Name = "Inputs", TabColor = new M.Color { Rgb = "2346C8" } };
        inputs.Rows.Add(Row(0, Text(0, "Assumptions", 6)));
        inputs.Rows.Add(Row(1, Text(0, "Growth", 0), Number(1, 0.08, 5)));
        inputs.Rows.Add(Row(2, Text(0, "Margin", 0), Number(1, 0.21, 5)));
        inputs.Rows.Add(Row(3, Text(0, "Start", 0), Number(1, 46023, 4)));
        inputs.Rows[0].Height = 24;
        inputs.Columns.Add(new M.ColumnProps { First = 0, Last = 0, Width = 18 });
        inputs.Columns.Add(new M.ColumnProps { First = 1, Last = 1, Width = 12 });
        inputs.Validations.Add(new M.DataValidation
        {
            Ranges = { "B2:B3" }, Type = "decimal", Operator = "between", Formula1 = "0", Formula2 = "1",
            Prompt = "A rate between 0% and 100%", ErrorTitle = "Out of range", Error = "Use a rate between 0% and 100%.",
        });
        wb.Sheets.Add(inputs);

        var model = new M.Worksheet { CreationId = "model", Name = "Model", Freeze = new M.FreezePanes { Rows = 1, Columns = 1 }, HideGridLines = true, ActiveCell = "B2" };
        model.Rows.Add(Row(0, Text(0, "Quarter", 1), Text(1, "Revenue", 1), Text(2, "Growth", 1), Text(3, "Profit", 1), Text(4, "Status", 1)));
        string[] quarters = ["Q1", "Q2", "Q3", "Q4"];
        double revenue = 20_000_000;
        for (uint i = 0; i < 4; i++)
        {
            var r = i + 1;
            var prev = revenue;
            if (i > 0) revenue *= 1.08;
            var row = Row(r,
                Text(0, quarters[i]),
                i == 0 ? Number(1, revenue, 2) : Formula(1, $"B{r}*(1+Inputs!$B$2)", revenue, 2),
                i == 0 ? new M.Cell { Column = 2, Style = 3 } : Formula(2, $"B{r + 1}/B{r}-1", revenue / prev - 1, 3),
                Formula(3, $"B{r + 1}*Margin", revenue * 0.21, 2),
                Text(4, i == 3 ? "At risk" : "On track"));
            model.Rows.Add(row);
        }
        model.Rows.Add(Row(5, Text(0, "Total"), Formula(1, "SUBTOTAL(109,Plan[Revenue])", 0, 2), new M.Cell { Column = 2 }, Formula(3, "SUBTOTAL(109,Plan[Profit])", 0, 2), new M.Cell { Column = 4 }));
        // A dynamic array: revenue sorted high to low, spilling down column G.
        double[] sortedRevenue = [25_194_240, 23_328_000, 21_600_000, 20_000_000];
        model.Rows[0].Cells.Add(new M.Cell { Column = 6, Text = "Sorted" });
        model.Rows[1].Cells.Add(new M.Cell { Column = 6, Formula = "_xlfn._xlws.SORT(B2:B5,1,-1)", Number = sortedRevenue[0], ArrayRange = "G2:G5", DynamicArray = true, Style = 2 });
        for (var i = 1; i < 4; i++)
        {
            model.Rows[i + 1].Cells.Add(new M.Cell { Column = 6, Number = sortedRevenue[i], Style = 2 });
        }
        model.Rows[1].Cells[0].Note = "Revenue for Q1 is the actual; later quarters grow by the Inputs rate.";
        model.Rows[1].Cells[4].Hyperlink = "#Inputs!B2";
        model.Columns.Add(new M.ColumnProps { First = 0, Last = 0, Width = 12 });
        model.Columns.Add(new M.ColumnProps { First = 1, Last = 4, Width = 14 });
        model.Rows[0].Height = 30;
        var table = new M.SheetTable { Name = "Plan", Range = "A1:E6", Style = "TableStyleMedium2", TotalsRow = true, RowStripes = true };
        table.Columns.Add(new M.TableColumn { Name = "Quarter", TotalsLabel = "Total" });
        table.Columns.Add(new M.TableColumn { Name = "Revenue", TotalsFunction = "sum" });
        table.Columns.Add(new M.TableColumn { Name = "Growth" });
        table.Columns.Add(new M.TableColumn { Name = "Profit", TotalsFunction = "sum" });
        table.Columns.Add(new M.TableColumn { Name = "Status" });
        model.Tables.Add(table);

        var growth = new M.ConditionalFormat { Ranges = { "C3:C5" } };
        growth.Rules.Add(new M.ConditionalRule
        {
            Type = "colorScale",
            ColorScale = new M.ColorScale
            {
                Points = { new M.ConditionalValue { Type = "min" }, new M.ConditionalValue { Type = "max" } },
                Colors = { new M.Color { Rgb = "FFFFFF" }, new M.Color { Rgb = "63BE7B" } },
            },
        });
        model.ConditionalFormats.Add(growth);
        var bars = new M.ConditionalFormat { Ranges = { "D2:D5" } };
        bars.Rules.Add(new M.ConditionalRule { Type = "dataBar", DataBar = new M.DataBar { Color = new M.Color { Rgb = "2346C8" } } });
        model.ConditionalFormats.Add(bars);
        var status = new M.ConditionalFormat { Ranges = { "E2:E5" } };
        status.Rules.Add(new M.ConditionalRule
        {
            Type = "containsText", Text = "risk",
            Format = new M.CellStyle { Font = new M.CellFont { Bold = true, Color = new M.Color { Rgb = "9C0006" } }, Fill = new M.CellFill { Pattern = "solid", Foreground = new M.Color { Rgb = "FFC7CE" } } },
        });
        model.ConditionalFormats.Add(status);
        var high = new M.ConditionalFormat { Ranges = { "B2:B5" } };
        high.Rules.Add(new M.ConditionalRule { Type = "cellIs", Operator = "greaterThan", Formulas = { "24000000" }, Format = new M.CellStyle { Font = new M.CellFont { Bold = true } } });
        high.Rules.Add(new M.ConditionalRule { Type = "iconSet", IconSet = new M.IconSet { Name = "3Arrows" } });
        model.ConditionalFormats.Add(high);
        model.Validations.Add(new M.DataValidation { Ranges = { "E2:E5" }, Type = "list", Formula1 = "\"On track,At risk,Late\"" });

        var chart = new M.Chart { Type = M.ChartType.Column, Title = new M.ChartTitle { Text = "Revenue and growth" }, Categories = { quarters } };
        chart.Series.Add(new M.ChartSeries { Name = "Revenue", Values = { 20e6, 21.6e6, 23.328e6, 25.19424e6 }, NumberFormat = "$#,##0.0,,\"M\"" });
        chart.Series.Add(new M.ChartSeries { Name = "Growth", Values = { double.NaN, 0.08, 0.08, 0.08 }, Type = M.ChartType.Line, SecondaryAxis = true, NumberFormat = "0%" });
        chart.SecondaryValueAxis = new M.ChartAxis();
        var drawing = new M.Drawing
        {
            CreationId = "chart1", Name = "Revenue chart", Chart = chart,
            From = new M.CellAnchor { Row = 7, Column = 0 }, To = new M.CellAnchor { Row = 24, Column = 6 },
            CategoriesSource = "Model!$A$2:$A$5",
        };
        drawing.SeriesSources.Add(new M.SeriesSource { Name = "Model!$B$1", Values = "Model!$B$2:$B$5" });
        drawing.SeriesSources.Add(new M.SeriesSource { Name = "Model!$C$1", Values = "Model!$C$2:$C$5" });
        model.Drawings.Add(drawing);
        model.Drawings.Add(new M.Drawing
        {
            CreationId = "logo", Name = "Logo", Picture = new M.Picture { ImageId = "png1" },
            From = new M.CellAnchor { Row = 0, Column = 6 }, To = new M.CellAnchor { Row = 3, Column = 7 },
        });
        wb.Images.Add(new M.ImageAsset { Id = "png1", ContentType = "image/png", Data = ByteString.CopyFrom(Png), PixelWidth = 1, PixelHeight = 1 });
        wb.Sheets.Add(model);
        wb.ActiveSheet = 1;
        wb.Names.Add(new M.DefinedName { Name = "Margin", RefersTo = "Inputs!$B$3", Comment = "Operating margin" });
        wb.Names.Add(new M.DefinedName { Name = "Growth", RefersTo = "Inputs!$B$2" });
        return wb;
    }

    public static byte[] Write(M.Workbook workbook)
    {
        var document = new M.Document { Id = "test", SchemaVersion = 1, Workbook = workbook };
        return XlsxWriter.Write(document.ToByteArray());
    }

    [Fact]
    public void SampleWorkbookValidates()
    {
        var bytes = Write(Sample());
        if (Environment.GetEnvironmentVariable("ARTIWRIGHT_OUT") is { Length: > 0 } dir)
        {
            File.WriteAllBytes(Path.Combine(dir, "workbook-sample.xlsx"), bytes);
        }
        var report = PackageValidator.Validate(bytes, DocumentKind.Spreadsheet);
        Assert.True(report.Valid, string.Join("\n", report.Issues.Select(i => $"{i.Code} {i.Part} {i.Path}: {i.Message}")));
    }

    [Fact]
    public void WritesCellsFormulasAndStyles()
    {
        using var doc = SpreadsheetDocument.Open(new MemoryStream(Write(Sample())), false);
        var book = doc.WorkbookPart!;
        Assert.Equal(["Inputs", "Model"], book.Workbook!.Sheets!.Elements<S.Sheet>().Select(s => s.Name!.Value));
        Assert.True(book.Workbook.CalculationProperties!.FullCalculationOnLoad!.Value);
        var model = (WorksheetPart)book.GetPartById(book.Workbook.Sheets!.Elements<S.Sheet>().Last().Id!);
        var b3 = model.Worksheet!.Descendants<S.Cell>().Single(c => c.CellReference == "B3");
        Assert.Equal("B2*(1+Inputs!$B$2)", b3.CellFormula!.Text);
        Assert.Equal("21600000", b3.CellValue!.Text);
        Assert.Single(model.TableDefinitionParts);
        Assert.Equal("A1:E6", model.TableDefinitionParts.Single().Table!.Reference!.Value);
        Assert.NotNull(model.DrawingsPart);
        Assert.Single(model.DrawingsPart!.ChartParts);
        var formula = model.DrawingsPart.ChartParts.Single().ChartSpace!.Descendants<DocumentFormat.OpenXml.Drawing.Charts.Formula>().Select(f => f.Text).ToList();
        Assert.Contains("Model!$B$2:$B$5", formula);
        Assert.Contains("Model!$A$2:$A$5", formula);
        Assert.NotNull(model.WorksheetCommentsPart);
        var g2 = model.Worksheet.Descendants<S.Cell>().Single(c => c.CellReference == "G2");
        Assert.Equal(1U, g2.CellMetaIndex!.Value);
        Assert.NotNull(book.CellMetadataPart);
        var formats = book.WorkbookStylesPart!.Stylesheet!.CellFormats!.Elements<S.CellFormat>().ToList();
        Assert.Equal(Sample().Styles.Count, formats.Count);
        Assert.Contains(book.WorkbookStylesPart.Stylesheet.NumberingFormats!.Elements<S.NumberingFormat>(), n => n.FormatCode == "$#,##0.0,,\"M\"");
    }

    [Fact]
    public void DeclaresTotalsRowCellsTheColumnsLeaveOut()
    {
        var wb = Sample();
        // Growth's totals cell (C6) gets a formula the table doesn't declare.
        var totals = wb.Sheets[1].Rows.Single(r => r.Index == 5);
        totals.Cells.Single(c => c.Column == 2).Formula = "AVERAGE(Plan[Growth])";
        using var doc = SpreadsheetDocument.Open(new MemoryStream(Write(wb)), false);
        var model = (WorksheetPart)doc.WorkbookPart!.GetPartById(doc.WorkbookPart.Workbook!.Sheets!.Elements<S.Sheet>().Last().Id!);
        var growth = model.TableDefinitionParts.Single().Table!.TableColumns!.Elements<S.TableColumn>().Single(c => c.Name == "Growth");
        Assert.Equal(S.TotalsRowFunctionValues.Custom, growth.TotalsRowFunction!.Value);
        Assert.Equal("AVERAGE(Plan[Growth])", growth.TotalsRowFormula!.Text);
        Assert.True(PackageValidator.Validate(Write(wb), DocumentKind.Spreadsheet).Valid);
    }

    [Theory]
    [InlineData("duplicate-sheet", "Two sheets are named")]
    [InlineData("bad-header", "must hold the column name")]
    [InlineData("bad-style", "uses style 99")]
    [InlineData("bad-sheet-name", "cannot contain")]
    [InlineData("chart-without-source", "needs one source per series")]
    public void RejectsInvalidWorkbooks(string defect, string message)
    {
        var wb = Sample();
        switch (defect)
        {
            case "duplicate-sheet":
                wb.Sheets[1].Name = "inputs";
                break;
            case "bad-header":
                wb.Sheets[1].Rows[0].Cells[1].Text = "Sales";
                break;
            case "bad-style":
                wb.Sheets[1].Rows[1].Cells[0].Style = 99;
                break;
            case "bad-sheet-name":
                wb.Sheets[0].Name = "In/puts";
                break;
            case "chart-without-source":
                wb.Sheets[1].Drawings[0].SeriesSources.RemoveAt(1);
                break;
        }
        var error = Assert.Throws<ArgumentException>(() => Write(wb));
        Assert.Contains(message, error.Message);
    }
}
