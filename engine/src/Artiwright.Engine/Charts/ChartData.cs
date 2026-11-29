using System.Globalization;
using M = Artiwright.Model.V1;

namespace Artiwright.Engine.Charts;

/// <summary>
/// Where each series' data lives in the embedded workbook (sheet "Sheet1"), and the cells to write.
/// Category charts: categories in column A from row 2, one column of values per series with the
/// series name in row 1. Scatter and bubble charts: X, Y (and size) columns per series.
/// </summary>
internal sealed class ChartData
{
    public const string Sheet = "Sheet1";

    public sealed record Cell(int Row, int Column, string? Text, double? Number);

    public sealed record SeriesRefs(string Name, string? Categories, string? X, string Values, string? Sizes);

    public List<Cell> Cells { get; } = [];
    public List<SeriesRefs> Series { get; } = [];
    public int PointCount { get; }

    /// <summary>Treemap and sunburst: the number of category levels (columns A onwards).</summary>
    public int Levels { get; }

    /// <summary>Treemap and sunburst: each point's category path, padded to <see cref="Levels"/>.</summary>
    public List<string[]> Paths { get; } = [];

    public ChartData(M.Chart chart)
    {
        if (chart.Type is M.ChartType.Treemap or M.ChartType.Sunburst)
        {
            // One column per level (outermost first), then the values.
            var s = chart.Series[0];
            PointCount = Math.Max(s.Values.Count, Math.Max(chart.CategoryPaths.Count, chart.Categories.Count));
            Levels = Math.Max(1, chart.CategoryPaths.Count == 0 ? 1 : chart.CategoryPaths.Max(c => c.Levels.Count));
            for (var l = 0; l < Levels; l++)
            {
                Cells.Add(new Cell(0, l, Levels == 1 ? "Category" : $"Level {l + 1}", null));
            }
            for (var p = 0; p < PointCount; p++)
            {
                var path = p < chart.CategoryPaths.Count
                    ? chart.CategoryPaths[p].Levels.ToList()
                    : [p < chart.Categories.Count ? chart.Categories[p] : (p + 1).ToString(CultureInfo.InvariantCulture)];
                // A shorter path is a point higher up: its own label repeats into the deeper levels.
                while (path.Count < Levels)
                {
                    path.Add(path[^1]);
                }
                Paths.Add([.. path]);
                for (var l = 0; l < Levels; l++)
                {
                    Cells.Add(new Cell(p + 1, l, path[l], null));
                }
            }
            Cells.Add(new Cell(0, Levels, SeriesName(s, 0), null));
            for (var p = 0; p < PointCount; p++)
            {
                AddNumber(p + 1, Levels, p < s.Values.Count ? s.Values[p] : double.NaN);
            }
            var categories = $"{Sheet}!$A$2:${Column(Levels - 1)}${PointCount + 1}";
            Series.Add(new SeriesRefs(Ref(Levels, 0), categories, null, Range(Levels, 1, PointCount), null));
            return;
        }
        if (chart.Type == M.ChartType.Histogram)
        {
            // Raw values, one column per series: the chart bins them.
            for (var i = 0; i < chart.Series.Count; i++)
            {
                var s = chart.Series[i];
                PointCount = Math.Max(PointCount, s.Values.Count);
                Cells.Add(new Cell(0, i, SeriesName(s, i), null));
                for (var p = 0; p < s.Values.Count; p++)
                {
                    AddNumber(p + 1, i, s.Values[p]);
                }
                Series.Add(new SeriesRefs(Ref(i, 0), null, null, Range(i, 1, s.Values.Count), null));
            }
            return;
        }
        var xy = chart.Type is M.ChartType.Scatter or M.ChartType.Bubble;
        if (xy)
        {
            var width = chart.Type == M.ChartType.Bubble ? 3 : 2;
            for (var i = 0; i < chart.Series.Count; i++)
            {
                var s = chart.Series[i];
                var col = i * width;
                var count = Math.Max(s.Values.Count, s.XValues.Count);
                PointCount = Math.Max(PointCount, count);
                Cells.Add(new Cell(0, col, "X", null));
                Cells.Add(new Cell(0, col + 1, SeriesName(s, i), null));
                for (var p = 0; p < count; p++)
                {
                    AddNumber(p + 1, col, p < s.XValues.Count ? s.XValues[p] : p + 1);
                    AddNumber(p + 1, col + 1, p < s.Values.Count ? s.Values[p] : double.NaN);
                }
                string? sizes = null;
                if (width == 3)
                {
                    Cells.Add(new Cell(0, col + 2, "Size", null));
                    for (var p = 0; p < count; p++)
                    {
                        AddNumber(p + 1, col + 2, p < s.Sizes.Count ? s.Sizes[p] : 1);
                    }
                    sizes = Range(col + 2, 1, count);
                }
                Series.Add(new SeriesRefs(Ref(col + 1, 0), null, Range(col, 1, count), Range(col + 1, 1, count), sizes));
            }
            return;
        }

        PointCount = Math.Max(chart.Categories.Count, chart.Series.Count == 0 ? 0 : chart.Series.Max(s => s.Values.Count));
        for (var p = 0; p < PointCount; p++)
        {
            Cells.Add(new Cell(p + 1, 0, p < chart.Categories.Count ? chart.Categories[p] : (p + 1).ToString(CultureInfo.InvariantCulture), null));
        }
        for (var i = 0; i < chart.Series.Count; i++)
        {
            var s = chart.Series[i];
            var col = i + 1;
            Cells.Add(new Cell(0, col, SeriesName(s, i), null));
            for (var p = 0; p < PointCount; p++)
            {
                AddNumber(p + 1, col, p < s.Values.Count ? s.Values[p] : double.NaN);
            }
            Series.Add(new SeriesRefs(Ref(col, 0), Range(0, 1, PointCount), null, Range(col, 1, PointCount), null));
        }
    }

    /// <summary>
    /// A chart in a workbook: the data lives in the workbook's own cells, named by the sources
    /// (formulas such as "Model!$B$2:$B$13"); the chart model holds the cached values.
    /// </summary>
    public ChartData(M.Chart chart, string categories, IReadOnlyList<M.SeriesSource> sources)
        : this(chart)
    {
        Cells.Clear();
        if (sources.Count != chart.Series.Count)
        {
            throw new ArgumentException($"A workbook chart needs one source per series ({chart.Series.Count}), got {sources.Count}.");
        }
        var xy = chart.Type is M.ChartType.Scatter or M.ChartType.Bubble;
        for (var i = 0; i < sources.Count; i++)
        {
            var src = sources[i];
            if (src.Values.Length == 0)
            {
                throw new ArgumentException($"Series {i + 1} of a workbook chart has no values source.");
            }
            if (!xy && chart.Type != M.ChartType.Histogram && categories.Length == 0)
            {
                throw new ArgumentException("A workbook chart needs a categories source.");
            }
            Series[i] = new SeriesRefs(
                src.Name,
                xy || categories.Length == 0 ? null : categories,
                xy ? (src.XValues.Length > 0 ? src.XValues : null) : null,
                src.Values,
                src.Sizes.Length > 0 ? src.Sizes : null);
        }
    }

    public static string SeriesName(M.ChartSeries s, int index) => s.Name.Length > 0 ? s.Name : $"Series {index + 1}";

    /// <summary>Blank points (NaN) are left out of the sheet, as Excel leaves the cell empty.</summary>
    private void AddNumber(int row, int col, double value)
    {
        if (!double.IsNaN(value))
        {
            Cells.Add(new Cell(row, col, null, value));
        }
    }

    public static string Column(int index)
    {
        var name = "";
        for (var n = index + 1; n > 0; n = (n - 1) / 26)
        {
            name = (char)('A' + (n - 1) % 26) + name;
        }
        return name;
    }

    private static string Ref(int col, int row) => $"{Sheet}!${Column(col)}${row + 1}";

    private static string Range(int col, int firstRow, int count) =>
        count <= 1 ? Ref(col, firstRow) : $"{Sheet}!${Column(col)}${firstRow + 1}:${Column(col)}${firstRow + count}";

    public static string Number(double value) => value.ToString("R", CultureInfo.InvariantCulture);
}
