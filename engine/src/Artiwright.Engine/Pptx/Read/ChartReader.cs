using System.Globalization;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using A = DocumentFormat.OpenXml.Drawing;
using C = DocumentFormat.OpenXml.Drawing.Charts;
using M = Artiwright.Model.V1;

namespace Artiwright.Engine.Pptx.Read;

/// <summary>
/// Reads a chart part (c:chartSpace) into the model from the values cached in the chart: types,
/// series, categories, axes, title, legend, labels and series colors. What it cannot map (Office
/// 2016 charts, odd layouts) is left to the file: the chart is then shown, not edited.
/// </summary>
internal sealed class ChartReader(Func<OpenXmlPart, DrawingReader> drawingFor)
{
    public M.Chart? Read(OpenXmlPart owner, string relationshipId)
    {
        OpenXmlPart? part;
        try { part = owner.GetPartById(relationshipId); }
        catch (ArgumentOutOfRangeException) { return null; }
        if (part is not ChartPart chartPart || chartPart.ChartSpace?.GetFirstChild<C.Chart>() is not { } chart) return null;
        try
        {
            return Chart(chartPart.ChartSpace, chart, drawingFor(chartPart));
        }
        catch (Exception ex) when (ex is FormatException or InvalidOperationException or ArgumentException or NullReferenceException)
        {
            if (Environment.GetEnvironmentVariable("ARTIWRIGHT_DEBUG_CHARTS") is not null) Console.Error.WriteLine($"chart {part.Uri}: {ex}");
            return null;
        }
    }

    /// <summary>
    /// Where a chart's data comes from in its workbook (sheet charts): the categories range and,
    /// per series, the name, values, x values and bubble sizes ranges.
    /// </summary>
    public static (string Categories, List<M.SeriesSource> Series) Sources(OpenXmlPart owner, string relationshipId)
    {
        var series = new List<M.SeriesSource>();
        var categories = "";
        OpenXmlPart? part;
        try { part = owner.GetPartById(relationshipId); }
        catch (ArgumentOutOfRangeException) { return (categories, series); }
        if (part is not ChartPart chartPart || chartPart.ChartSpace?.GetFirstChild<C.Chart>()?.PlotArea is not { } plot) return (categories, series);
        static string Ref(OpenXmlElement? holder) => holder?.Descendants<C.Formula>().FirstOrDefault()?.Text ?? "";
        foreach (var ser in plot.ChildElements.Where(IsGroup).SelectMany(g => g.ChildElements.Where(e => e.LocalName == "ser")))
        {
            if (categories.Length == 0) categories = Ref(ser.GetFirstChild<C.CategoryAxisData>());
            series.Add(new M.SeriesSource
            {
                Name = Ref(ser.GetFirstChild<C.SeriesText>()),
                Values = Ref((OpenXmlElement?)ser.GetFirstChild<C.Values>() ?? ser.GetFirstChild<C.YValues>()),
                XValues = Ref(ser.GetFirstChild<C.XValues>()),
                Sizes = Ref(ser.GetFirstChild<C.BubbleSize>()),
            });
        }
        return (categories, series);
    }

    private static M.Chart? Chart(C.ChartSpace space, C.Chart chart, DrawingReader drawing)
    {
        var plot = chart.PlotArea;
        if (plot is null) return null;
        var groups = plot.ChildElements.Where(IsGroup).ToList();
        if (groups.Count == 0) return null;

        var result = new M.Chart();
        var axes = plot.ChildElements.Where(e => e is C.CategoryAxis or C.ValueAxis or C.DateAxis or C.SeriesAxis).ToList();
        var primaryValueAxisId = AxisId(axes.OfType<C.ValueAxis>().FirstOrDefault());

        var first = true;
        HashSet<string?>? firstAxes = null;
        foreach (var group in groups)
        {
            var (type, threeD) = TypeOf(group);
            if (type == M.ChartType.Unspecified) continue;
            // A group on axes other than the first group's is on the secondary axes.
            var ids = group.Elements<C.AxisId>().Select(a => a.Val?.InnerText).ToHashSet();
            firstAxes ??= ids;
            var secondary = !ids.SetEquals(firstAxes);
            if (first)
            {
                result.Type = type;
                result.ThreeD = threeD;
                result.Grouping = Grouping(group);
                result.VaryColors = group.GetFirstChild<C.VaryColors>()?.Val?.Value ?? false;
                if (group.GetFirstChild<C.GapWidth>()?.Val?.Value is { } gap) result.GapWidth = gap;
                if (group.GetFirstChild<C.Overlap>()?.Val?.Value is { } overlap) result.Overlap = overlap;
                if (group.GetFirstChild<C.HoleSize>()?.Val?.Value is { } hole) result.HoleSize = hole;
                if (group.GetFirstChild<C.FirstSliceAngle>()?.Val?.Value is { } angle) result.FirstSliceAngle = angle;
                if (group.GetFirstChild<C.RadarStyle>()?.Val?.InnerText is { } radar) result.RadarStyle = radar == "marker" ? "" : radar;
                if (group.GetFirstChild<C.DataLabels>() is { } labels) result.Labels = Labels(labels, drawing);
                result.UpDownBars = group.GetFirstChild<C.UpDownBars>() is not null;
                result.HighLowLines = type == M.ChartType.Stock && group.GetFirstChild<C.HighLowLines>() is not null && !result.UpDownBars;
            }
            foreach (var ser in group.ChildElements.Where(e => e.LocalName == "ser"))
            {
                var series = Series(ser, drawing, result, first && result.Series.Count == 0);
                if (!first) series.Type = type;
                series.SecondaryAxis = secondary;
                result.Series.Add(series);
            }
            first = false;
        }
        if (result.Series.Count == 0) return null;

        if (chart.Title is { } title && chart.AutoTitleDeleted?.Val?.Value != true)
        {
            result.Title = new M.ChartTitle { Text = Text(title.ChartText), Overlay = title.Overlay?.Val?.Value ?? false };
        }
        if (chart.Legend is { } legend)
        {
            result.Legend = new M.ChartLegend
            {
                Position = legend.LegendPosition?.Val?.InnerText ?? "r",
                Overlay = legend.GetFirstChild<C.Overlay>()?.Val?.Value ?? false,
                Props = TextProps(legend, drawing),
            };
        }
        else
        {
            result.Legend = new M.ChartLegend { Hidden = true };
        }

        // Axes: the first category (or date) axis and the value axes, in order.
        var category = axes.FirstOrDefault(a => a is C.CategoryAxis or C.DateAxis);
        var values = axes.OfType<C.ValueAxis>().ToList();
        if (result.Type is M.ChartType.Scatter or M.ChartType.Bubble)
        {
            // Scatter charts have two value axes: x first.
            if (values.Count > 0) result.CategoryAxis = Axis(values[0], drawing);
            if (values.Count > 1) result.ValueAxis = Axis(values[1], drawing);
        }
        else
        {
            if (category is not null) result.CategoryAxis = Axis(category, drawing);
            if (values.Count > 0) result.ValueAxis = Axis(values[0], drawing);
            if (values.Count > 1 && AxisId(values[1]) != primaryValueAxisId) result.SecondaryValueAxis = Axis(values[1], drawing);
        }

        if (space.GetFirstChild<C.ChartShapeProperties>() is { } spaceProps)
        {
            if (drawing.FillIn(spaceProps) is { } bg) result.Background = bg;
            if (drawing.Line(spaceProps.GetFirstChild<A.Outline>()) is { } border) result.Border = border;
        }
        if (plot.GetFirstChild<C.ShapeProperties>() is { } plotProps && drawing.FillIn(plotProps) is { } plotFill)
        {
            result.PlotBackground = plotFill;
        }
        if (chart.DisplayBlanksAs?.Val?.InnerText is { } blanks) result.BlanksAs = blanks;
        return result;
    }

    /// <summary>The text formatting in an element's c:txPr (its first paragraph's defaults), when it has one.</summary>
    private static M.ChartTextProps? TextProps(OpenXmlElement holder, DrawingReader drawing)
    {
        var run = holder.GetFirstChild<C.TextProperties>()?.Descendants<A.DefaultRunProperties>().FirstOrDefault();
        if (run is null) return null;
        var props = new M.ChartTextProps();
        if (run.FontSize?.Value is { } size) props.Size = size;
        if (run.Bold?.Value is { } bold) props.Bold = bold;
        if (run.Italic?.Value is { } italic) props.Italic = italic;
        if (drawing.ColorIn(run.GetFirstChild<A.SolidFill>()) is { } color) props.Color = color;
        if (run.GetFirstChild<A.LatinFont>()?.Typeface?.Value is { Length: > 0 } font) props.Font = font;
        return props;
    }

    /// <summary>An axis id as written: PowerPoint writes negative ids, which the typed accessor rejects.</summary>
    private static string? AxisId(OpenXmlElement? axis) => axis?.GetFirstChild<C.AxisId>()?.Val?.InnerText;

    private static bool IsGroup(OpenXmlElement e) => e is C.BarChart or C.Bar3DChart or C.LineChart or C.Line3DChart
        or C.AreaChart or C.Area3DChart or C.PieChart or C.Pie3DChart or C.DoughnutChart or C.ScatterChart
        or C.BubbleChart or C.RadarChart or C.StockChart or C.OfPieChart or C.SurfaceChart or C.Surface3DChart;

    private static (M.ChartType Type, bool ThreeD) TypeOf(OpenXmlElement group) => group switch
    {
        C.BarChart bar => (bar.BarDirection?.Val?.InnerText == "bar" ? M.ChartType.Bar : M.ChartType.Column, false),
        C.Bar3DChart bar => (bar.BarDirection?.Val?.InnerText == "bar" ? M.ChartType.Bar : M.ChartType.Column, true),
        C.LineChart => (M.ChartType.Line, false),
        C.Line3DChart => (M.ChartType.Line, true),
        C.AreaChart => (M.ChartType.Area, false),
        C.Area3DChart => (M.ChartType.Area, true),
        C.PieChart => (M.ChartType.Pie, false),
        C.Pie3DChart => (M.ChartType.Pie, true),
        C.DoughnutChart => (M.ChartType.Doughnut, false),
        C.ScatterChart => (M.ChartType.Scatter, false),
        C.BubbleChart => (M.ChartType.Bubble, false),
        C.RadarChart => (M.ChartType.Radar, false),
        C.StockChart => (M.ChartType.Stock, false),
        C.OfPieChart ofPie => (ofPie.OfPieType?.Val?.InnerText == "bar" ? M.ChartType.BarOfPie : M.ChartType.PieOfPie, false),
        C.SurfaceChart surface => (surface.Wireframe?.Val?.Value == true ? M.ChartType.Contour : M.ChartType.Contour, false),
        C.Surface3DChart => (M.ChartType.Surface, false),
        _ => (M.ChartType.Unspecified, false),
    };

    private static M.ChartGrouping Grouping(OpenXmlElement group)
    {
        var value = group.GetFirstChild<C.BarGrouping>()?.Val?.InnerText ?? group.GetFirstChild<C.Grouping>()?.Val?.InnerText;
        return value switch
        {
            "clustered" => M.ChartGrouping.Clustered,
            "stacked" => M.ChartGrouping.Stacked,
            "percentStacked" => M.ChartGrouping.PercentStacked,
            "standard" => M.ChartGrouping.Standard,
            _ => M.ChartGrouping.Unspecified,
        };
    }

    private static M.ChartSeries Series(OpenXmlElement ser, DrawingReader drawing, M.Chart chart, bool takeCategories)
    {
        var series = new M.ChartSeries();
        if (ser.GetFirstChild<C.SeriesText>() is { } tx)
        {
            series.Name = tx.GetFirstChild<C.NumericValue>()?.Text ?? Strings(tx).FirstOrDefault() ?? "";
        }
        var categories = ser.GetFirstChild<C.CategoryAxisData>() ?? (OpenXmlElement?)ser.GetFirstChild<C.XValues>();
        var values = ser.GetFirstChild<C.Values>() ?? (OpenXmlElement?)ser.GetFirstChild<C.YValues>();
        if (ser.GetFirstChild<C.XValues>() is { } x)
        {
            series.XValues.AddRange(Numbers(x));
        }
        else if (takeCategories && categories is not null)
        {
            var labels = Strings(categories);
            chart.Categories.AddRange(labels.Count > 0 ? labels : Numbers(categories).Select(n => n.ToString(CultureInfo.InvariantCulture)));
        }
        if (values is not null) series.Values.AddRange(Numbers(values));
        if (ser.GetFirstChild<C.BubbleSize>() is { } sizes) series.Sizes.AddRange(Numbers(sizes));
        if (ser.GetFirstChild<C.ChartShapeProperties>() is { } spPr)
        {
            if (drawing.FillIn(spPr) is { } fill) series.Fill = fill;
            if (drawing.Line(spPr.GetFirstChild<A.Outline>()) is { } line) series.Line = line;
        }
        // A scatter series without a line is written with an invisible one: read it as markers only.
        if (chart.Type == M.ChartType.Scatter && series.Line is { Fill.KindCase: M.Fill.KindOneofCase.None_, HasWidth: false }) series.Line = null;
        if (ser.GetFirstChild<C.Smooth>()?.Val?.Value == true) series.Smooth = true;
        foreach (var t in ser.Elements<C.Trendline>())
        {
            var trend = new M.Trendline
            {
                Type = t.TrendlineType?.Val?.InnerText ?? "linear",
                Name = t.TrendlineName?.Text ?? "",
                DisplayEquation = t.DisplayEquation?.Val?.Value ?? false,
                DisplayRSquared = t.DisplayRSquaredValue?.Val?.Value ?? false,
            };
            if (t.PolynomialOrder?.Val?.Value is { } order) trend.Order = order;
            if (t.Period?.Val?.Value is { } period) trend.Period = (int)period;
            if (t.Forward?.Val?.Value is { } forward) trend.Forward = forward;
            if (t.Backward?.Val?.Value is { } backward) trend.Backward = backward;
            if (drawing.Line(t.ChartShapeProperties?.GetFirstChild<A.Outline>()) is { } trendLine) trend.Line = trendLine;
            series.Trendlines.Add(trend);
        }
        foreach (var e in ser.Elements<C.ErrorBars>())
        {
            var bars = new M.ErrorBars
            {
                Direction = e.ErrorDirection?.Val?.InnerText ?? "",
                BarType = e.ErrorBarType?.Val?.InnerText ?? "both",
                ValueType = e.ErrorBarValueType?.Val?.InnerText ?? "fixedVal",
                NoEndCap = e.NoEndCap?.Val?.Value ?? false,
                Value = e.ErrorBarValue?.Val?.Value ?? 0,
            };
            if (bars.Direction == "y" && chart.Type is not (M.ChartType.Scatter or M.ChartType.Bubble)) bars.Direction = "";
            if (e.Plus is { } plus) bars.Plus.AddRange(Numbers(plus));
            if (e.Minus is { } minus) bars.Minus.AddRange(Numbers(minus));
            if (drawing.Line(e.ChartShapeProperties?.GetFirstChild<A.Outline>()) is { } barLine) bars.Line = barLine;
            series.ErrorBars.Add(bars);
        }
        if (ser.GetFirstChild<C.InvertIfNegative>()?.Val?.Value == true) series.InvertIfNegative = true;
        if (ser.GetFirstChild<C.Explosion>()?.Val?.Value is { } explosion) series.Explosion = (int)explosion;
        if (ser.GetFirstChild<C.DataLabels>() is { } labelsEl)
        {
            series.Labels = Labels(labelsEl, drawing);
            // Deleted point labels: the series labels only the rest.
            var deleted = labelsEl.Elements<C.DataLabel>()
                .Where(d => d.GetFirstChild<C.Delete>()?.Val?.Value == true)
                .Select(d => d.Index?.Val?.Value ?? 0)
                .ToHashSet();
            var count = Math.Max(series.Values.Count, series.XValues.Count);
            if (deleted.Count > 0 && deleted.Count < count)
            {
                series.Labels.Points.AddRange(Enumerable.Range(0, count).Select(p => (uint)p).Where(p => !deleted.Contains(p)));
            }
            // Points whose label sits elsewhere than the series' labels.
            foreach (var d in labelsEl.Elements<C.DataLabel>())
            {
                if (d.GetFirstChild<C.DataLabelPosition>()?.Val?.InnerText is { Length: > 0 } at && at != series.Labels.Position)
                {
                    series.Labels.PointPositions[d.Index?.Val?.Value ?? 0] = at;
                }
            }
        }
        if (ser.GetFirstChild<C.Marker>() is { } marker)
        {
            var m = new M.ChartMarker { Symbol = marker.Symbol?.Val?.InnerText ?? "" };
            if (marker.Size?.Val?.Value is { } size) m.Size = size;
            if (marker.ChartShapeProperties is { } mp)
            {
                if (drawing.FillIn(mp) is { } mf) m.Fill = mf;
                if (drawing.Line(mp.GetFirstChild<A.Outline>()) is { } ml) m.Line = ml;
            }
            series.Marker = m;
        }
        foreach (var point in ser.Elements<C.DataPoint>())
        {
            var format = new M.DataPointFormat { Index = point.Index?.Val?.Value ?? 0 };
            if (point.ChartShapeProperties is { } pp)
            {
                if (drawing.FillIn(pp) is { } pf) format.Fill = pf;
                if (drawing.Line(pp.GetFirstChild<A.Outline>()) is { } pl) format.Line = pl;
            }
            if (point.Explosion?.Val?.Value is { } pe) format.Explosion = (int)pe;
            series.Points.Add(format);
        }
        return series;
    }

    private static M.DataLabels Labels(C.DataLabels labels, DrawingReader drawing)
    {
        var result = new M.DataLabels
        {
            ShowValue = labels.GetFirstChild<C.ShowValue>()?.Val?.Value ?? false,
            ShowCategory = labels.GetFirstChild<C.ShowCategoryName>()?.Val?.Value ?? false,
            ShowSeries = labels.GetFirstChild<C.ShowSeriesName>()?.Val?.Value ?? false,
            ShowPercent = labels.GetFirstChild<C.ShowPercent>()?.Val?.Value ?? false,
            Position = labels.GetFirstChild<C.DataLabelPosition>()?.Val?.InnerText ?? "",
            NumberFormat = labels.GetFirstChild<C.NumberingFormat>()?.FormatCode?.Value ?? "",
            Separator = labels.GetFirstChild<C.Separator>()?.Text ?? "",
            Props = TextProps(labels, drawing),
        };
        return result;
    }

    private static M.ChartAxis Axis(OpenXmlElement axis, DrawingReader drawing)
    {
        var result = new M.ChartAxis
        {
            Hidden = axis.GetFirstChild<C.Delete>()?.Val?.Value ?? false,
            MajorGridlines = axis.GetFirstChild<C.MajorGridlines>() is not null,
            MinorGridlines = axis.GetFirstChild<C.MinorGridlines>() is not null,
            TickLabelPosition = axis.GetFirstChild<C.TickLabelPosition>()?.Val?.InnerText is { } tick and not "nextTo" ? tick : "",
            Props = TextProps(axis, drawing),
        };
        if (axis.GetFirstChild<C.Scaling>() is { } scaling)
        {
            if (scaling.MinAxisValue?.Val?.Value is { } min) result.Min = min;
            if (scaling.MaxAxisValue?.Val?.Value is { } max) result.Max = max;
            if (scaling.LogBase?.Val?.Value is { } log) result.LogBase = log;
            result.Reverse = scaling.Orientation?.Val?.InnerText == "maxMin";
        }
        if (axis.GetFirstChild<C.MajorUnit>()?.Val?.Value is { } major) result.MajorUnit = major;
        if (axis.GetFirstChild<C.MinorUnit>()?.Val?.Value is { } minor) result.MinorUnit = minor;
        if (axis.GetFirstChild<C.TickLabelSkip>()?.Val?.Value is > 1 and var skip) result.LabelEvery = (uint)skip;
        if (axis.GetFirstChild<C.NumberingFormat>() is { SourceLinked.Value: false, FormatCode.Value: { Length: > 0 } code }) result.NumberFormat = code;
        if (axis.GetFirstChild<C.CrossesAt>()?.Val?.Value is { } crosses) result.CrossesAt = crosses;
        if (axis.GetFirstChild<C.Title>() is { } title) result.Title = new M.ChartTitle { Text = Text(title.ChartText) };
        if (axis.GetFirstChild<C.MajorGridlines>()?.ChartShapeProperties?.GetFirstChild<A.Outline>() is { } grid && drawing.Line(grid) is { } gridLine)
        {
            result.Gridline = gridLine;
        }
        return result;
    }

    /// <summary>A title's text: rich text runs joined, or the cached text of a cell reference.</summary>
    private static string Text(C.ChartText? text)
    {
        if (text is null) return "";
        if (text.RichText is { } rich)
        {
            return string.Join("\n", rich.Elements<A.Paragraph>().Select(p => string.Concat(p.Elements<A.Run>().Select(r => r.Text?.Text ?? ""))));
        }
        return Strings(text).FirstOrDefault() ?? "";
    }

    private static List<string> Strings(OpenXmlElement holder)
    {
        var cache = holder.Descendants<C.StringCache>().FirstOrDefault();
        if (cache is not null) return Points(cache).Select(p => p.Text ?? "").ToList();
        var multi = holder.Descendants<C.MultiLevelStringCache>().FirstOrDefault();
        if (multi?.GetFirstChild<C.Level>() is { } level) return Points(level).Select(p => p.Text ?? "").ToList();
        if (holder.Descendants<C.StringLiteral>().FirstOrDefault() is { } literal) return Points(literal).Select(p => p.Text ?? "").ToList();
        return [];
    }

    private static List<double> Numbers(OpenXmlElement holder)
    {
        var cache = holder.Descendants<C.NumberingCache>().FirstOrDefault() ?? (OpenXmlElement?)holder.Descendants<C.NumberLiteral>().FirstOrDefault();
        if (cache is null) return [];
        return Points(cache).Select(p => double.TryParse(p.Text, NumberStyles.Float, CultureInfo.InvariantCulture, out var v) ? v : double.NaN).ToList();
    }

    /// <summary>Cached points in index order, with gaps as empty values.</summary>
    private static List<C.NumericValue> Points(OpenXmlElement cache)
    {
        var count = (int)(cache.GetFirstChild<C.PointCount>()?.Val?.Value ?? 0);
        var points = cache.Elements().Where(e => e.LocalName == "pt").Select(pt =>
            ((int)(pt.GetAttributes().FirstOrDefault(a => a.LocalName == "idx").Value is { } idx ? uint.Parse(idx, CultureInfo.InvariantCulture) : 0),
             pt.Elements<C.NumericValue>().FirstOrDefault())).ToList();
        count = Math.Max(count, points.Count == 0 ? 0 : points.Max(p => p.Item1) + 1);
        var result = Enumerable.Range(0, count).Select(_ => new C.NumericValue("")).ToList();
        foreach (var (idx, v) in points)
        {
            if (idx < count && v is not null) result[idx] = v;
        }
        return result;
    }
}
