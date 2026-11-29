using DocumentFormat.OpenXml;
using Artiwright.Engine.Common;
using A = DocumentFormat.OpenXml.Drawing;
using C = DocumentFormat.OpenXml.Drawing.Charts;
using M = Artiwright.Model.V1;

namespace Artiwright.Engine.Charts;

/// <summary>
/// Writes a model chart as c:chartSpace. Every visual default of Office's modern chart style is
/// written explicitly (series colors, line widths, gridlines, text sizes and colors), so PowerPoint,
/// other readers and the Artiwright renderer draw the same thing. Child order follows the schema.
/// </summary>
internal static class ChartWriter
{
    private const uint CategoryAxisId = 111_111_111;
    private const uint ValueAxisId = 222_222_222;
    // Secondary axes (combo charts): a hidden category axis paired with a value axis on the right.
    private const uint SecondaryCategoryAxisId = 333_333_333;
    private const uint SecondaryValueAxisId = 444_444_444;
    // The depth axis of 3D line, 3D area and surface charts.
    private const uint SeriesAxisId = 555_555_555;

    // Office defaults (2013+ chart style): 9 pt labels, 14 pt title, text at 65% of tx1.
    public const int LabelSize = 1197;
    public const int TitleSize = 1862;

    /// <summary>A chart part. <paramref name="workbookRelationshipId"/> is the embedded workbook (slides); null in a workbook.</summary>
    public static C.ChartSpace Write(M.Chart chart, ChartData data, string? workbookRelationshipId)
    {
        if (chart.Type == M.ChartType.Unspecified)
        {
            throw new ArgumentException("Chart type is required.");
        }
        if (chart.Series.Count == 0)
        {
            throw new ArgumentException("A chart needs at least one series.");
        }

        var inner = new C.Chart();
        if (chart.Title is { } title)
        {
            inner.AppendChild(Title(title, TitleSize));
        }
        inner.AppendChild(new C.AutoTitleDeleted { Val = chart.Title is null });
        if (View3D(chart) is { } view)
        {
            inner.AppendChild(view);
        }
        inner.AppendChild(PlotArea(chart, data));
        if (chart.Legend is not { Hidden: true })
        {
            inner.AppendChild(Legend(chart.Legend ?? new M.ChartLegend()));
        }
        inner.AppendChild(new C.PlotVisibleOnly { Val = true });
        inner.AppendChild(new C.DisplayBlanksAs
        {
            Val = chart.BlanksAs switch
            {
                "zero" => C.DisplayBlanksAsValues.Zero,
                "span" => C.DisplayBlanksAsValues.Span,
                _ => C.DisplayBlanksAsValues.Gap,
            },
        });

        var space = new C.ChartSpace(
            new C.Date1904 { Val = false },
            new C.EditingLanguage { Val = "en-US" },
            new C.RoundedCorners { Val = false },
            inner,
            ShapeProperties(chart.Background ?? NoFill, chart.Border ?? new M.Line { Fill = NoFill }),
            TextProperties(chart.Props, LabelSize, null));
        if (workbookRelationshipId is not null)
        {
            space.AppendChild(new C.ExternalData(new C.AutoUpdate { Val = false }) { Id = workbookRelationshipId });
        }
        space.AddNamespaceDeclaration("c", "http://schemas.openxmlformats.org/drawingml/2006/chart");
        space.AddNamespaceDeclaration("a", "http://schemas.openxmlformats.org/drawingml/2006/main");
        space.AddNamespaceDeclaration("r", "http://schemas.openxmlformats.org/officeDocument/2006/relationships");
        return space;
    }

    // ------------------------------------------------------------------ plot area

    private static C.PlotArea PlotArea(M.Chart chart, ChartData data)
    {
        var plot = new C.PlotArea(new C.Layout());
        var groups = Groups(chart);
        foreach (var g in groups)
        {
            var grouping = g.Type == chart.Type ? chart.Grouping : M.ChartGrouping.Unspecified;
            plot.AppendChild(g.Secondary
                ? TypeElement(chart, data, g.Type, g.Series, grouping, SecondaryCategoryAxisId, SecondaryValueAxisId)
                : TypeElement(chart, data, g.Type, g.Series, grouping, CategoryAxisId, ValueAxisId));
        }
        switch (chart.Type)
        {
            case M.ChartType.Pie or M.ChartType.Doughnut or M.ChartType.PieOfPie or M.ChartType.BarOfPie:
                break;
            case M.ChartType.Scatter or M.ChartType.Bubble:
                plot.AppendChild(ValueAxis(chart.CategoryAxis, CategoryAxisId, ValueAxisId, C.AxisPositionValues.Bottom, gridlines: false));
                plot.AppendChild(ValueAxis(chart.ValueAxis, ValueAxisId, CategoryAxisId, C.AxisPositionValues.Left, gridlines: true));
                break;
            default:
            {
                var horizontal = chart.Type == M.ChartType.Bar;
                plot.AppendChild(CategoryAxis(chart.CategoryAxis, horizontal ? C.AxisPositionValues.Left : C.AxisPositionValues.Bottom));
                plot.AppendChild(ValueAxis(
                    chart.ValueAxis,
                    ValueAxisId,
                    CategoryAxisId,
                    horizontal ? C.AxisPositionValues.Bottom : C.AxisPositionValues.Left,
                    gridlines: true,
                    // Office puts line points in the middle of each category; areas run edge to edge
                    // (in a combo chart, only when every series is an area).
                    between: groups.Any(g => g.Type is M.ChartType.Bar or M.ChartType.Column or M.ChartType.Stock or M.ChartType.Line),
                    // Bars listed top to bottom (categories reversed): the value axis stays along the
                    // bottom by crossing at the last category, as Office's "at maximum category".
                    crossesMax: horizontal && chart.CategoryAxis?.Reverse == true));
                if (HasSeriesAxis(chart))
                {
                    // Surface charts label the depth axis with the series; 3D lines and areas hide it.
                    plot.AppendChild(SeriesAxis(hidden: chart.Type != M.ChartType.Surface));
                }
                if (groups.Any(g => g.Secondary))
                {
                    plot.AppendChild(CategoryAxis(new M.ChartAxis { Hidden = true }, C.AxisPositionValues.Bottom, SecondaryCategoryAxisId, SecondaryValueAxisId));
                    plot.AppendChild(ValueAxis(
                        chart.SecondaryValueAxis,
                        SecondaryValueAxisId,
                        SecondaryCategoryAxisId,
                        C.AxisPositionValues.Right,
                        gridlines: false,
                        between: groups.Any(g => g.Type is M.ChartType.Bar or M.ChartType.Column or M.ChartType.Stock or M.ChartType.Line),
                        crossesMax: true));
                }
                break;
            }
        }
        if (chart.PlotBackground is not null)
        {
            plot.AppendChild(ShapeProperties(chart.PlotBackground, null));
        }
        return plot;
    }

    private sealed record Group(M.ChartType Type, bool Secondary, List<int> Series);

    /// <summary>
    /// Series grouped into chart groups by their own type and axis, in drawing order: areas, then
    /// bars, then lines, so lines stay on top. A chart without combo series is one group.
    /// </summary>
    private static List<Group> Groups(M.Chart chart)
    {
        var combo = chart.Type is M.ChartType.Column or M.ChartType.Line or M.ChartType.Area;
        var groups = new List<Group>();
        for (var i = 0; i < chart.Series.Count; i++)
        {
            var s = chart.Series[i];
            var type = s.Type == M.ChartType.Unspecified ? chart.Type : s.Type;
            if ((type != chart.Type || s.SecondaryAxis) && !combo)
            {
                throw new ArgumentException($"Series {i + 1}: combo series (another type or the secondary axis) need a column, line or area chart.");
            }
            if (type is not (M.ChartType.Column or M.ChartType.Line or M.ChartType.Area) && type != chart.Type)
            {
                throw new ArgumentException($"Series {i + 1}: a combo series can be a column, line or area series, not {type}.");
            }
            var group = groups.Find(g => g.Type == type && g.Secondary == s.SecondaryAxis);
            if (group is null)
            {
                groups.Add(group = new Group(type, s.SecondaryAxis, []));
            }
            group.Series.Add(i);
        }
        if (chart.ThreeD)
        {
            if (chart.Type is not (M.ChartType.Column or M.ChartType.Bar or M.ChartType.Line or M.ChartType.Area or M.ChartType.Pie))
            {
                throw new ArgumentException($"3D is for column, bar, line, area and pie charts, not {chart.Type}.");
            }
            if (groups.Count > 1 || groups.Any(g => g.Secondary))
            {
                throw new ArgumentException("A 3D chart cannot have combo series (another type or the secondary axis).");
            }
        }
        static int Rank(M.ChartType t) => t switch { M.ChartType.Area => 0, M.ChartType.Line => 2, _ => 1 };
        return [.. groups.OrderBy(g => Rank(g.Type)).ThenBy(g => g.Secondary)];
    }

    private static OpenXmlCompositeElement TypeElement(M.Chart chart, ChartData data, M.ChartType type, List<int> series, M.ChartGrouping grouping, uint catId, uint valId)
    {
        var vary = chart.VaryColors || type is M.ChartType.Pie or M.ChartType.Doughnut or M.ChartType.PieOfPie or M.ChartType.BarOfPie;
        switch (type)
        {
            case M.ChartType.Bar or M.ChartType.Column when chart.ThreeD:
            {
                var el = new C.Bar3DChart(
                    new C.BarDirection { Val = type == M.ChartType.Bar ? C.BarDirectionValues.Bar : C.BarDirectionValues.Column },
                    new C.BarGrouping { Val = BarGrouping(grouping) },
                    new C.VaryColors { Val = vary });
                AppendSeries(el, chart, data, type, series, vary);
                AppendChartLabels(el, chart.Labels);
                el.AppendChild(new C.GapWidth { Val = (ushort)Math.Clamp(chart.HasGapWidth ? chart.GapWidth : 150, 0, 500) });
                el.AppendChild(new C.Shape { Val = C.ShapeValues.Box });
                return AxisIds(el, catId, valId);
            }
            case M.ChartType.Line when chart.ThreeD:
            {
                var el = new C.Line3DChart(new C.Grouping { Val = Grouping(grouping) }, new C.VaryColors { Val = false });
                AppendSeries(el, chart, data, type, series, false);
                AppendChartLabels(el, chart.Labels);
                return SeriesAxisIds(AxisIds(el, catId, valId));
            }
            case M.ChartType.Area when chart.ThreeD:
            {
                var el = new C.Area3DChart(new C.Grouping { Val = Grouping(grouping) }, new C.VaryColors { Val = false });
                AppendSeries(el, chart, data, type, series, false);
                AppendChartLabels(el, chart.Labels);
                return SeriesAxisIds(AxisIds(el, catId, valId));
            }
            case M.ChartType.Pie when chart.ThreeD:
            {
                var el = new C.Pie3DChart(new C.VaryColors { Val = true });
                AppendSeries(el, chart, data, type, series, true);
                AppendChartLabels(el, chart.Labels);
                return el;
            }
            case M.ChartType.PieOfPie or M.ChartType.BarOfPie:
            {
                var el = new C.OfPieChart(
                    new C.OfPieType { Val = type == M.ChartType.PieOfPie ? C.OfPieValues.Pie : C.OfPieValues.Bar },
                    new C.VaryColors { Val = true });
                AppendSeries(el, chart, data, type, series, true);
                AppendChartLabels(el, chart.Labels);
                el.AppendChild(new C.GapWidth { Val = 100 });
                AppendSplit(el, chart.Split);
                el.AppendChild(new C.SeriesLines(ShapeProperties(null, Line(Theme(M.ThemeColor.Tx1, 35_000, 65_000), 9525))));
                return el;
            }
            case M.ChartType.Surface:
            {
                var el = new C.Surface3DChart(new C.Wireframe { Val = chart.Wireframe });
                AppendSeries(el, chart, data, type, series, false);
                el.AppendChild(BandFormats(chart.Wireframe));
                return SeriesAxisIds(AxisIds(el, catId, valId));
            }
            case M.ChartType.Contour:
            {
                var el = new C.SurfaceChart(new C.Wireframe { Val = chart.Wireframe });
                AppendSeries(el, chart, data, type, series, false);
                el.AppendChild(BandFormats(chart.Wireframe));
                return SeriesAxisIds(AxisIds(el, catId, valId));
            }
            case M.ChartType.Bar or M.ChartType.Column:
            {
                var stacked = grouping is M.ChartGrouping.Stacked or M.ChartGrouping.PercentStacked;
                var el = new C.BarChart(
                    new C.BarDirection { Val = type == M.ChartType.Bar ? C.BarDirectionValues.Bar : C.BarDirectionValues.Column },
                    new C.BarGrouping { Val = BarGrouping(grouping) },
                    new C.VaryColors { Val = vary });
                AppendSeries(el, chart, data, type, series, vary);
                AppendChartLabels(el, chart.Labels);
                el.AppendChild(new C.GapWidth { Val = (ushort)Math.Clamp(chart.HasGapWidth ? chart.GapWidth : stacked ? 150 : 219, 0, 500) });
                el.AppendChild(new C.Overlap { Val = (sbyte)Math.Clamp(chart.HasOverlap ? chart.Overlap : stacked ? 100 : -27, -100, 100) });
                return AxisIds(el, catId, valId);
            }
            case M.ChartType.Line:
            {
                var el = new C.LineChart(new C.Grouping { Val = Grouping(grouping) }, new C.VaryColors { Val = false });
                AppendSeries(el, chart, data, type, series, false);
                AppendChartLabels(el, chart.Labels);
                el.AppendChild(new C.ShowMarker { Val = true });
                return AxisIds(el, catId, valId);
            }
            case M.ChartType.Area:
            {
                var el = new C.AreaChart(new C.Grouping { Val = Grouping(grouping) }, new C.VaryColors { Val = false });
                AppendSeries(el, chart, data, type, series, false);
                AppendChartLabels(el, chart.Labels);
                return AxisIds(el, catId, valId);
            }
            case M.ChartType.Pie:
            {
                var el = new C.PieChart(new C.VaryColors { Val = true });
                AppendSeries(el, chart, data, type, series, true);
                AppendChartLabels(el, chart.Labels);
                el.AppendChild(new C.FirstSliceAngle { Val = (ushort)Math.Clamp(chart.FirstSliceAngle, 0, 360) });
                return el;
            }
            case M.ChartType.Doughnut:
            {
                var el = new C.DoughnutChart(new C.VaryColors { Val = true });
                AppendSeries(el, chart, data, type, series, true);
                AppendChartLabels(el, chart.Labels);
                el.AppendChild(new C.FirstSliceAngle { Val = (ushort)Math.Clamp(chart.FirstSliceAngle, 0, 360) });
                el.AppendChild(new C.HoleSize { Val = (byte)Math.Clamp(chart.HasHoleSize ? chart.HoleSize : 75, 10, 90) });
                return el;
            }
            case M.ChartType.Scatter:
            {
                var el = new C.ScatterChart(new C.ScatterStyle { Val = C.ScatterStyleValues.LineMarker }, new C.VaryColors { Val = false });
                AppendSeries(el, chart, data, type, series, false);
                AppendChartLabels(el, chart.Labels);
                return AxisIds(el, catId, valId);
            }
            case M.ChartType.Bubble:
            {
                var el = new C.BubbleChart(new C.VaryColors { Val = false });
                AppendSeries(el, chart, data, type, series, false);
                AppendChartLabels(el, chart.Labels);
                // No chart-level c:bubble3D: schema-valid, but PowerPoint repairs bubble charts that have it.
                el.AppendChild(new C.BubbleScale { Val = 100U });
                el.AppendChild(new C.ShowNegativeBubbles { Val = false });
                return AxisIds(el, catId, valId);
            }
            case M.ChartType.Radar:
            {
                var style = chart.RadarStyle switch
                {
                    "filled" => C.RadarStyleValues.Filled,
                    "standard" => C.RadarStyleValues.Standard,
                    _ => C.RadarStyleValues.Marker,
                };
                var el = new C.RadarChart(new C.RadarStyle { Val = style }, new C.VaryColors { Val = false });
                AppendSeries(el, chart, data, type, series, false);
                AppendChartLabels(el, chart.Labels);
                return AxisIds(el, catId, valId);
            }
            case M.ChartType.Stock:
            {
                if (chart.Series.Count is not (3 or 4))
                {
                    throw new ArgumentException("A stock chart needs 3 series (high, low, close) or 4 (open, high, low, close).");
                }
                var el = new C.StockChart();
                AppendSeries(el, chart, data, type, series, false);
                AppendChartLabels(el, chart.Labels);
                if (chart.HighLowLines || !chart.UpDownBars)
                {
                    el.AppendChild(new C.HighLowLines(ShapeProperties(null, Line(Theme(M.ThemeColor.Tx1, 75_000, 25_000), 9525))));
                }
                if (chart.UpDownBars && chart.Series.Count == 4)
                {
                    el.AppendChild(new C.UpDownBars(
                        new C.GapWidth { Val = 150 },
                        new C.UpBars(ShapeProperties(Solid(Theme(M.ThemeColor.Lt1)), Line(Theme(M.ThemeColor.Tx1, 65_000, 35_000), 9525))),
                        new C.DownBars(ShapeProperties(Solid(Theme(M.ThemeColor.Tx1, 65_000, 35_000)), Line(Theme(M.ThemeColor.Tx1, 65_000, 35_000), 9525)))));
                }
                return AxisIds(el, catId, valId);
            }
            default:
                throw new ArgumentException($"Unsupported chart type {type}.");
        }
    }

    private static OpenXmlCompositeElement AxisIds(OpenXmlCompositeElement el, uint catId, uint valId)
    {
        el.AppendChild(new C.AxisId { Val = catId });
        el.AppendChild(new C.AxisId { Val = valId });
        return el;
    }

    private static OpenXmlCompositeElement SeriesAxisIds(OpenXmlCompositeElement el)
    {
        el.AppendChild(new C.AxisId { Val = SeriesAxisId });
        return el;
    }

    /// <summary>Surface bands (one per value interval) in the series color cycle, as Office colors them.</summary>
    private static C.BandFormats BandFormats(bool wireframe) => new(Enumerable.Range(0, 18).Select(i =>
        new C.BandFormat(
            new C.Index { Val = (uint)i },
            wireframe
                ? ShapeProperties(null, Line(SeriesColor(i), 19050))
                : ShapeProperties(Solid(SeriesColor(i)), new M.Line { Fill = NoFill }))));

    private static bool HasSeriesAxis(M.Chart chart) =>
        chart.Type is M.ChartType.Surface or M.ChartType.Contour || (chart.ThreeD && chart.Type is M.ChartType.Line or M.ChartType.Area);

    /// <summary>Which points go to the second plot of a pie-of-pie or bar-of-pie (none set: Office's automatic split).</summary>
    private static void AppendSplit(C.OfPieChart el, M.PieSplit? split)
    {
        if (split is null || split.By.Length == 0)
        {
            el.AppendChild(new C.SecondPieSize { Val = (ushort)Math.Clamp(split?.HasSecondSize == true ? split.SecondSize : 75, 5, 200) });
            return;
        }
        el.AppendChild(new C.SplitType
        {
            Val = split.By switch
            {
                "position" => C.SplitValues.Position,
                "value" => C.SplitValues.Value,
                "percent" => C.SplitValues.Percent,
                "custom" => C.SplitValues.Custom,
                _ => throw new ArgumentException($"Split by \"{split.By}\": use position, value, percent or custom."),
            },
        });
        if (split.By == "custom")
        {
            el.AppendChild(new C.CustomSplit(split.Points.Distinct().Order().Select(p => new C.SecondPiePoint { Val = p })));
        }
        else
        {
            el.AppendChild(new C.SplitPosition { Val = split.Value });
        }
        el.AppendChild(new C.SecondPieSize { Val = (ushort)Math.Clamp(split.HasSecondSize ? split.SecondSize : 75, 5, 200) });
    }

    /// <summary>The 3D view: Office's defaults per type; contour charts look straight down.</summary>
    private static C.View3D? View3D(M.Chart chart)
    {
        (sbyte X, ushort Y, bool RightAngles, byte Perspective)? view = chart.Type switch
        {
            M.ChartType.Contour => (90, 0, false, 0),
            M.ChartType.Surface => (15, 20, false, 30),
            M.ChartType.Pie when chart.ThreeD => (30, 0, false, 30),
            _ when chart.ThreeD => (15, 20, true, 30),
            _ => null,
        };
        if (view is not { } v)
        {
            return null;
        }
        return new C.View3D(
            new C.RotateX { Val = v.X },
            new C.RotateY { Val = v.Y },
            new C.RightAngleAxes { Val = v.RightAngles },
            new C.Perspective { Val = v.Perspective });
    }

    private static C.SeriesAxis SeriesAxis(bool hidden) => new(
        new C.AxisId { Val = SeriesAxisId },
        new C.Scaling(new C.Orientation { Val = C.OrientationValues.MinMax }),
        new C.Delete { Val = hidden },
        new C.AxisPosition { Val = C.AxisPositionValues.Bottom },
        new C.MajorTickMark { Val = C.TickMarkValues.None },
        new C.MinorTickMark { Val = C.TickMarkValues.None },
        new C.TickLabelPosition { Val = C.TickLabelPositionValues.NextTo },
        ShapeProperties(NoFill, new M.Line { Fill = NoFill }),
        TextProperties(null, LabelSize, null, axis: true),
        new C.CrossingAxis { Val = ValueAxisId },
        new C.Crosses { Val = C.CrossesValues.AutoZero });

    private static C.BarGroupingValues BarGrouping(M.ChartGrouping g) => g switch
    {
        M.ChartGrouping.Stacked => C.BarGroupingValues.Stacked,
        M.ChartGrouping.PercentStacked => C.BarGroupingValues.PercentStacked,
        M.ChartGrouping.Standard => C.BarGroupingValues.Standard,
        _ => C.BarGroupingValues.Clustered,
    };

    private static C.GroupingValues Grouping(M.ChartGrouping g) => g switch
    {
        M.ChartGrouping.Stacked => C.GroupingValues.Stacked,
        M.ChartGrouping.PercentStacked => C.GroupingValues.PercentStacked,
        _ => C.GroupingValues.Standard,
    };

    // ------------------------------------------------------------------ series

    /// <summary>The group's series, keeping their index in the whole chart (idx, order and color).</summary>
    private static void AppendSeries(OpenXmlCompositeElement parent, M.Chart chart, ChartData data, M.ChartType type, List<int> series, bool varyColors)
    {
        foreach (var i in series)
        {
            parent.AppendChild(Series(chart, type, chart.Series[i], i, data.Series[i], data.PointCount, varyColors));
        }
    }

    private static OpenXmlCompositeElement Series(M.Chart chart, M.ChartType type, M.ChartSeries s, int i, ChartData.SeriesRefs refs, int points, bool varyColors)
    {
        var color = SeriesColor(i);
        var name = ChartData.SeriesName(s, i);
        // 3D lines are ribbons: filled like areas.
        var lineLike = (type is M.ChartType.Line && !chart.ThreeD) || type is M.ChartType.Scatter or M.ChartType.Radar or M.ChartType.Stock;
        var ser = NewSeries(type);
        ser.AppendChild(new C.Index { Val = (uint)i });
        ser.AppendChild(new C.Order { Val = (uint)i });
        // A series named by a cell, or (in a workbook, when no cell holds the name) by its text.
        ser.AppendChild(refs.Name.Length > 0
            ? new C.SeriesText(new C.StringReference(
                new C.Formula(refs.Name),
                new C.StringCache(new C.PointCount { Val = 1U }, new C.StringPoint(new C.NumericValue(name)) { Index = 0U })))
            : new C.SeriesText(new C.NumericValue(name)));

        // Series look: filled bars, areas and slices; 2.25 pt lines; stock series draw no line.
        var filled = !lineLike || (type == M.ChartType.Radar && chart.RadarStyle == "filled");
        if (type == M.ChartType.Stock)
        {
            ser.AppendChild(ShapeProperties(null, s.Line ?? new M.Line { Fill = NoFill }));
        }
        else if (filled)
        {
            var slices = type is M.ChartType.Pie or M.ChartType.Doughnut or M.ChartType.PieOfPie or M.ChartType.BarOfPie;
            ser.AppendChild(ShapeProperties(
                s.Fill ?? Solid(color),
                s.Line ?? (slices ? Line(Theme(M.ThemeColor.Lt1), 19050) : new M.Line { Fill = NoFill })));
        }
        else
        {
            var scatterMarkersOnly = type == M.ChartType.Scatter && s.Line is null && !s.Smooth;
            ser.AppendChild(ShapeProperties(null, s.Line ?? (scatterMarkersOnly ? new M.Line { Fill = NoFill } : Line(color, 28575, round: true))));
        }

        switch (type)
        {
            case M.ChartType.Bar or M.ChartType.Column or M.ChartType.Bubble:
                ser.AppendChild(new C.InvertIfNegative { Val = s.InvertIfNegative });
                break;
            case M.ChartType.Line or M.ChartType.Scatter or M.ChartType.Radar or M.ChartType.Stock:
                ser.AppendChild(Marker(s.Marker, type, chart.RadarStyle, color));
                break;
            case M.ChartType.Pie or M.ChartType.Doughnut or M.ChartType.PieOfPie or M.ChartType.BarOfPie:
                if (s.HasExplosion)
                {
                    ser.AppendChild(new C.Explosion { Val = (uint)Math.Max(0, s.Explosion) });
                }
                break;
        }

        foreach (var point in DataPoints(chart, type, s, points, varyColors))
        {
            ser.AppendChild(point);
        }
        if (s.Labels is { } labels)
        {
            ser.AppendChild(DataLabels(labels, type, s.Values.Count));
        }
        if (type is not (M.ChartType.Pie or M.ChartType.Doughnut or M.ChartType.Radar or M.ChartType.Stock
            or M.ChartType.PieOfPie or M.ChartType.BarOfPie or M.ChartType.Surface or M.ChartType.Contour) && !chart.ThreeD)
        {
            foreach (var t in s.Trendlines)
            {
                ser.AppendChild(Trendline(t, color));
            }
            foreach (var e in s.ErrorBars)
            {
                ser.AppendChild(ErrorBars(e, type));
            }
        }

        var format = s.NumberFormat.Length > 0 ? s.NumberFormat : "General";
        if (type is M.ChartType.Scatter or M.ChartType.Bubble)
        {
            ser.AppendChild(new C.XValues(NumberReference(refs.X!, s.XValues.Count > 0 ? s.XValues : Enumerable.Range(1, s.Values.Count).Select(v => (double)v), "General")));
            ser.AppendChild(new C.YValues(NumberReference(refs.Values, s.Values, format)));
            if (type == M.ChartType.Bubble)
            {
                ser.AppendChild(new C.BubbleSize(NumberReference(refs.Sizes!, Pad(s.Sizes, Math.Max(s.Values.Count, s.XValues.Count), 1), "General")));
                ser.AppendChild(new C.Bubble3D { Val = false });
            }
            else
            {
                ser.AppendChild(new C.Smooth { Val = s.Smooth });
            }
            return ser;
        }

        ser.AppendChild(new C.CategoryAxisData(StringReference(refs.Categories!, Categories(chart, points))));
        ser.AppendChild(new C.Values(NumberReference(refs.Values, Pad(s.Values, points, double.NaN), format)));
        if (type == M.ChartType.Line)
        {
            ser.AppendChild(new C.Smooth { Val = s.Smooth });
        }
        return ser;
    }

    private static OpenXmlCompositeElement NewSeries(M.ChartType type) => type switch
    {
        M.ChartType.Bar or M.ChartType.Column => new C.BarChartSeries(),
        M.ChartType.Line or M.ChartType.Stock => new C.LineChartSeries(),
        M.ChartType.Area => new C.AreaChartSeries(),
        M.ChartType.Pie or M.ChartType.Doughnut or M.ChartType.PieOfPie or M.ChartType.BarOfPie => new C.PieChartSeries(),
        M.ChartType.Surface or M.ChartType.Contour => new C.SurfaceChartSeries(),
        M.ChartType.Scatter => new C.ScatterChartSeries(),
        M.ChartType.Bubble => new C.BubbleChartSeries(),
        M.ChartType.Radar => new C.RadarChartSeries(),
        _ => throw new ArgumentException($"Unsupported chart type {type}."),
    };

    private static IEnumerable<string> Categories(M.Chart chart, int points) =>
        Enumerable.Range(0, points).Select(p => p < chart.Categories.Count ? chart.Categories[p] : (p + 1).ToString(System.Globalization.CultureInfo.InvariantCulture));

    private static IEnumerable<double> Pad(IEnumerable<double> values, int count, double fill)
    {
        var list = values.ToList();
        return Enumerable.Range(0, count).Select(i => i < list.Count ? list[i] : fill);
    }

    /// <summary>Explicit per-point formats: varied colors and the model's overrides.</summary>
    private static IEnumerable<C.DataPoint> DataPoints(M.Chart chart, M.ChartType type, M.ChartSeries s, int points, bool varyColors)
    {
        var overrides = s.Points.ToDictionary(p => p.Index);
        var slices = type is M.ChartType.Pie or M.ChartType.Doughnut or M.ChartType.PieOfPie or M.ChartType.BarOfPie;
        var count = varyColors ? points : 0;
        var indexes = Enumerable.Range(0, count).Select(i => (uint)i).Union(overrides.Keys).Order();
        foreach (var index in indexes)
        {
            overrides.TryGetValue(index, out var o);
            var dp = new C.DataPoint(new C.Index { Val = index });
            if (type is M.ChartType.Bar or M.ChartType.Column or M.ChartType.Bubble)
            {
                dp.AppendChild(new C.InvertIfNegative { Val = s.InvertIfNegative });
            }
            if (o?.Marker is { } marker && type is M.ChartType.Line or M.ChartType.Scatter or M.ChartType.Radar)
            {
                dp.AppendChild(Marker(marker, type, chart.RadarStyle, SeriesColor((int)index)));
            }
            if (type == M.ChartType.Bubble)
            {
                dp.AppendChild(new C.Bubble3D { Val = false });
            }
            if (o?.HasExplosion == true && slices)
            {
                dp.AppendChild(new C.Explosion { Val = (uint)Math.Max(0, o.Explosion) });
            }
            var fill = o?.Fill ?? (varyColors ? Solid(SeriesColor((int)index)) : s.Fill ?? null);
            var line = o?.Line ?? (slices ? s.Line ?? Line(Theme(M.ThemeColor.Lt1), 19050) : s.Line);
            dp.AppendChild(ShapeProperties(fill, line));
            yield return dp;
        }
    }

    private static C.Marker Marker(M.ChartMarker? marker, M.ChartType type, string radarStyle, M.Color color)
    {
        // Office defaults: no markers on line and radar charts, 5 pt circles on scatter charts.
        var symbol = marker?.Symbol is { Length: > 0 } sym
            ? sym
            : type == M.ChartType.Scatter || (type == M.ChartType.Radar && radarStyle is "" or "marker") ? "circle" : "none";
        var m = new C.Marker(new C.Symbol { Val = Enums.Check(new C.MarkerStyleValues(symbol), "marker symbol") });
        if (symbol != "none")
        {
            m.AppendChild(new C.Size { Val = (byte)Math.Clamp(marker?.HasSize == true ? marker.Size : 5, 2, 72) });
            m.AppendChild(ShapeProperties(marker?.Fill ?? Solid(color), marker?.Line ?? Line(color, 9525)));
        }
        return m;
    }

    // ------------------------------------------------------------------ labels, trendlines, error bars

    private static void AppendChartLabels(OpenXmlCompositeElement el, M.DataLabels? labels)
    {
        if (labels is not null)
        {
            el.AppendChild(DataLabels(labels, null));
        }
    }

    private static C.DataLabels DataLabels(M.DataLabels l, M.ChartType? type, int points = 0)
    {
        var el = new C.DataLabels();
        // Labels on some points only: the others are deleted, as PowerPoint writes it. Points placed
        // apart from the rest get a label of their own, in index order.
        var shown = l.Points.Count > 0 ? l.Points.ToHashSet() : null;
        for (uint p = 0; p < points; p++)
        {
            if (shown is not null && !shown.Contains(p))
            {
                el.AppendChild(new C.DataLabel(new C.Index { Val = p }, new C.Delete { Val = true }));
            }
            else if (l.PointPositions.TryGetValue(p, out var at) && at.Length > 0)
            {
                el.AppendChild(PointLabel(l, p, at));
            }
        }
        if (l.NumberFormat.Length > 0)
        {
            el.AppendChild(new C.NumberingFormat { FormatCode = l.NumberFormat, SourceLinked = false });
        }
        el.AppendChild(ShapeProperties(NoFill, new M.Line { Fill = NoFill }));
        el.AppendChild(TextProperties(l.Props, LabelSize, null));
        if (l.Position.Length > 0)
        {
            el.AppendChild(new C.DataLabelPosition { Val = Enums.Check(new C.DataLabelPositionValues(l.Position), "data label position") });
        }
        el.AppendChild(new C.ShowLegendKey { Val = false });
        el.AppendChild(new C.ShowValue { Val = l.ShowValue });
        el.AppendChild(new C.ShowCategoryName { Val = l.ShowCategory });
        el.AppendChild(new C.ShowSeriesName { Val = l.ShowSeries });
        el.AppendChild(new C.ShowPercent { Val = l.ShowPercent });
        el.AppendChild(new C.ShowBubbleSize { Val = false });
        if (l.Separator.Length > 0)
        {
            el.AppendChild(new C.Separator(l.Separator));
        }
        if (type is M.ChartType.Pie or M.ChartType.Doughnut or M.ChartType.PieOfPie or M.ChartType.BarOfPie)
        {
            el.AppendChild(new C.ShowLeaderLines { Val = true });
        }
        return el;
    }

    /// <summary>One point's label, like the series' but at another position (c:dLbl repeats the settings).</summary>
    private static C.DataLabel PointLabel(M.DataLabels l, uint index, string position)
    {
        var el = new C.DataLabel(new C.Index { Val = index });
        if (l.NumberFormat.Length > 0)
        {
            el.AppendChild(new C.NumberingFormat { FormatCode = l.NumberFormat, SourceLinked = false });
        }
        el.AppendChild(ShapeProperties(NoFill, new M.Line { Fill = NoFill }));
        el.AppendChild(TextProperties(l.Props, LabelSize, null));
        el.AppendChild(new C.DataLabelPosition { Val = Enums.Check(new C.DataLabelPositionValues(position), "data label position") });
        el.AppendChild(new C.ShowLegendKey { Val = false });
        el.AppendChild(new C.ShowValue { Val = l.ShowValue });
        el.AppendChild(new C.ShowCategoryName { Val = l.ShowCategory });
        el.AppendChild(new C.ShowSeriesName { Val = l.ShowSeries });
        el.AppendChild(new C.ShowPercent { Val = l.ShowPercent });
        el.AppendChild(new C.ShowBubbleSize { Val = false });
        if (l.Separator.Length > 0)
        {
            el.AppendChild(new C.Separator(l.Separator));
        }
        return el;
    }

    private static C.Trendline Trendline(M.Trendline t, M.Color color)
    {
        var el = new C.Trendline();
        if (t.Name.Length > 0)
        {
            el.AppendChild(new C.TrendlineName(t.Name));
        }
        el.AppendChild(ShapeProperties(null, t.Line ?? Line(color, 19050, dash: "sysDot", round: true)));
        el.AppendChild(new C.TrendlineType { Val = Enums.Check(new C.TrendlineValues(t.Type.Length > 0 ? t.Type : "linear"), "trendline type") });
        if (t.Type == "poly")
        {
            el.AppendChild(new C.PolynomialOrder { Val = (byte)Math.Clamp(t.HasOrder ? t.Order : 2, 2, 6) });
        }
        if (t.Type == "movingAvg")
        {
            el.AppendChild(new C.Period { Val = (uint)Math.Clamp(t.HasPeriod ? t.Period : 2, 2, 255) });
        }
        if (t.HasForward)
        {
            el.AppendChild(new C.Forward { Val = t.Forward });
        }
        if (t.HasBackward)
        {
            el.AppendChild(new C.Backward { Val = t.Backward });
        }
        el.AppendChild(new C.DisplayRSquaredValue { Val = t.DisplayRSquared });
        el.AppendChild(new C.DisplayEquation { Val = t.DisplayEquation });
        return el;
    }

    private static C.ErrorBars ErrorBars(M.ErrorBars e, M.ChartType type)
    {
        var el = new C.ErrorBars();
        if (type is M.ChartType.Scatter or M.ChartType.Bubble)
        {
            el.AppendChild(new C.ErrorDirection { Val = e.Direction == "x" ? C.ErrorBarDirectionValues.X : C.ErrorBarDirectionValues.Y });
        }
        el.AppendChild(new C.ErrorBarType { Val = Enums.Check(new C.ErrorBarValues(e.BarType.Length > 0 ? e.BarType : "both"), "error bar type") });
        var valueType = e.ValueType.Length > 0 ? e.ValueType : "fixedVal";
        el.AppendChild(new C.ErrorBarValueType { Val = Enums.Check(new C.ErrorValues(valueType), "error value type") });
        el.AppendChild(new C.NoEndCap { Val = e.NoEndCap });
        if (valueType == "cust")
        {
            el.AppendChild(new C.Plus(NumberLiteral(e.Plus)));
            el.AppendChild(new C.Minus(NumberLiteral(e.Minus)));
        }
        else if (valueType != "stdErr")
        {
            el.AppendChild(new C.ErrorBarValue { Val = e.Value });
        }
        el.AppendChild(ShapeProperties(null, e.Line ?? Line(Theme(M.ThemeColor.Tx1, 65_000, 35_000), 9525)));
        return el;
    }

    // ------------------------------------------------------------------ axes

    private static C.CategoryAxis CategoryAxis(M.ChartAxis? axis, C.AxisPositionValues position, uint id = CategoryAxisId, uint crossing = ValueAxisId)
    {
        var el = new C.CategoryAxis(
            new C.AxisId { Val = id },
            Scaling(axis),
            new C.Delete { Val = axis?.Hidden ?? false },
            new C.AxisPosition { Val = position });
        if (axis?.MajorGridlines == true)
        {
            el.AppendChild(new C.MajorGridlines(ShapeProperties(null, axis.Gridline ?? Gridline)));
        }
        if (axis?.Title is { } title)
        {
            el.AppendChild(Title(title, LabelSize + 133, vertical: position == C.AxisPositionValues.Left || position == C.AxisPositionValues.Right));
        }
        el.AppendChild(new C.NumberingFormat { FormatCode = axis?.NumberFormat is { Length: > 0 } f ? f : "General", SourceLinked = axis?.NumberFormat is not { Length: > 0 } });
        el.AppendChild(new C.MajorTickMark { Val = TickMark(axis?.MajorTickMark, C.TickMarkValues.None) });
        el.AppendChild(new C.MinorTickMark { Val = C.TickMarkValues.None });
        el.AppendChild(new C.TickLabelPosition { Val = TickLabels(axis) });
        el.AppendChild(ShapeProperties(NoFill, axis?.Line ?? AxisLine));
        el.AppendChild(TextProperties(axis?.Props, LabelSize, null, axis: true));
        el.AppendChild(new C.CrossingAxis { Val = crossing });
        el.AppendChild(new C.Crosses { Val = C.CrossesValues.AutoZero });
        el.AppendChild(new C.AutoLabeled { Val = true });
        el.AppendChild(new C.LabelAlignment { Val = C.LabelAlignmentValues.Center });
        el.AppendChild(new C.LabelOffset { Val = 100 });
        if (axis?.LabelEvery is > 1 and var every)
        {
            el.AppendChild(new C.TickLabelSkip { Val = (int)every });
            el.AppendChild(new C.TickMarkSkip { Val = (int)every });
        }
        el.AppendChild(new C.NoMultiLevelLabels { Val = false });
        return el;
    }

    /// <param name="crossesMax">The secondary value axis: it crosses its category axis at the maximum, on the right.</param>
    private static C.ValueAxis ValueAxis(M.ChartAxis? axis, uint id, uint crossing, C.AxisPositionValues position, bool gridlines, bool between = false, bool crossesMax = false)
    {
        var el = new C.ValueAxis(
            new C.AxisId { Val = id },
            Scaling(axis),
            new C.Delete { Val = axis?.Hidden ?? false },
            new C.AxisPosition { Val = position });
        // Without axis options, value axes show major gridlines (x value axes do not); with options,
        // the model decides (the facade fills in the default).
        if (axis is null ? gridlines : axis.MajorGridlines)
        {
            el.AppendChild(new C.MajorGridlines(ShapeProperties(null, axis?.Gridline ?? Gridline)));
        }
        if (axis?.MinorGridlines == true)
        {
            el.AppendChild(new C.MinorGridlines(ShapeProperties(null, axis.Gridline ?? Gridline)));
        }
        if (axis?.Title is { } title)
        {
            el.AppendChild(Title(title, LabelSize + 133, vertical: position == C.AxisPositionValues.Left || position == C.AxisPositionValues.Right));
        }
        el.AppendChild(new C.NumberingFormat { FormatCode = axis?.NumberFormat is { Length: > 0 } f ? f : "General", SourceLinked = axis?.NumberFormat is not { Length: > 0 } });
        el.AppendChild(new C.MajorTickMark { Val = TickMark(axis?.MajorTickMark, C.TickMarkValues.None) });
        el.AppendChild(new C.MinorTickMark { Val = C.TickMarkValues.None });
        el.AppendChild(new C.TickLabelPosition { Val = TickLabels(axis) });
        el.AppendChild(ShapeProperties(NoFill, axis?.Line ?? new M.Line { Fill = NoFill }));
        el.AppendChild(TextProperties(axis?.Props, LabelSize, null, axis: true));
        el.AppendChild(new C.CrossingAxis { Val = crossing });
        if (axis?.HasCrossesAt == true)
        {
            el.AppendChild(new C.CrossesAt { Val = axis.CrossesAt });
        }
        else
        {
            el.AppendChild(new C.Crosses { Val = crossesMax ? C.CrossesValues.Maximum : C.CrossesValues.AutoZero });
        }
        el.AppendChild(new C.CrossBetween { Val = between ? C.CrossBetweenValues.Between : C.CrossBetweenValues.MidpointCategory });
        if (axis?.HasMajorUnit == true)
        {
            el.AppendChild(new C.MajorUnit { Val = axis.MajorUnit });
        }
        if (axis?.HasMinorUnit == true)
        {
            el.AppendChild(new C.MinorUnit { Val = axis.MinorUnit });
        }
        return el;
    }

    private static C.Scaling Scaling(M.ChartAxis? axis)
    {
        var el = new C.Scaling();
        if (axis?.HasLogBase == true)
        {
            el.AppendChild(new C.LogBase { Val = Math.Clamp(axis.LogBase, 2, 1000) });
        }
        el.AppendChild(new C.Orientation { Val = axis?.Reverse == true ? C.OrientationValues.MaxMin : C.OrientationValues.MinMax });
        if (axis?.HasMax == true)
        {
            el.AppendChild(new C.MaxAxisValue { Val = axis.Max });
        }
        if (axis?.HasMin == true)
        {
            el.AppendChild(new C.MinAxisValue { Val = axis.Min });
        }
        return el;
    }

    private static C.TickMarkValues TickMark(string? value, C.TickMarkValues fallback) =>
        value is { Length: > 0 } v ? Enums.Check(new C.TickMarkValues(v), "tick mark") : fallback;

    private static C.TickLabelPositionValues TickLabels(M.ChartAxis? axis) =>
        axis?.TickLabelPosition is { Length: > 0 } v ? Enums.Check(new C.TickLabelPositionValues(v), "tick label position") : C.TickLabelPositionValues.NextTo;

    // ------------------------------------------------------------------ title, legend, text

    /// <param name="vertical">Titles of vertical axes read bottom to top, as in Office.</param>
    private static C.Title Title(M.ChartTitle title, int defaultSize, bool vertical = false)
    {
        var run = RunProperties<A.RunProperties>(title.Props, defaultSize, false);
        return new C.Title(
            new C.ChartText(new C.RichText(
                new A.BodyProperties { Rotation = vertical ? -5_400_000 : 0, UseParagraphSpacing = true, Vertical = A.TextVerticalValues.Horizontal, Anchor = A.TextAnchoringTypeValues.Center, AnchorCenter = true },
                new A.ListStyle(),
                new A.Paragraph(
                    new A.ParagraphProperties(RunProperties<A.DefaultRunProperties>(title.Props, defaultSize, false)),
                    new A.Run(run, new A.Text(title.Text))))),
            new C.Overlay { Val = title.Overlay },
            ShapeProperties(NoFill, new M.Line { Fill = NoFill }));
    }

    private static C.Legend Legend(M.ChartLegend legend)
    {
        var position = legend.Position.Length > 0 ? legend.Position : "b";
        return new C.Legend(
            new C.LegendPosition { Val = Enums.Check(new C.LegendPositionValues(position), "legend position") },
            new C.Overlay { Val = legend.Overlay },
            ShapeProperties(NoFill, new M.Line { Fill = NoFill }),
            TextProperties(legend.Props, LabelSize, null));
    }

    /// <param name="axis">
    /// Axis labels use rot="-60000000", Office's "automatic" rotation. Anywhere else PowerPoint reads it
    /// as a literal angle (-1000° turns legends and data labels by 80°), so other text uses 0.
    /// </param>
    private static C.TextProperties TextProperties(M.ChartTextProps? props, int defaultSize, bool? bold, bool axis = false) =>
        new(
            new A.BodyProperties { Rotation = axis ? -60_000_000 : 0, UseParagraphSpacing = true, Vertical = A.TextVerticalValues.Horizontal, Anchor = A.TextAnchoringTypeValues.Center, AnchorCenter = true },
            new A.ListStyle(),
            new A.Paragraph(new A.ParagraphProperties(RunProperties<A.DefaultRunProperties>(props, defaultSize, bold)), new A.EndParagraphRunProperties { Language = "en-US" }));

    /// <summary>Run properties with Office's chart defaults: text at 65% of tx1, theme body font.</summary>
    private static T RunProperties<T>(M.ChartTextProps? props, int defaultSize, bool? bold)
        where T : A.TextCharacterPropertiesType, new()
    {
        var el = new T
        {
            FontSize = props?.HasSize == true ? Math.Clamp(props.Size, 100, 400_000) : defaultSize,
            Bold = props?.HasBold == true ? props.Bold : bold ?? false,
            Italic = props?.HasItalic == true && props.Italic,
            Kerning = 1200,
            Baseline = 0,
        };
        el.AppendChild(new A.SolidFill(DrawingMapper.Color(props?.Color ?? Theme(M.ThemeColor.Tx1, 65_000, 35_000))));
        var font = props?.Font is { Length: > 0 } f ? f : "+mn-lt";
        el.AppendChild(new A.LatinFont { Typeface = font });
        return el;
    }

    // ------------------------------------------------------------------ data references

    private static C.StringReference StringReference(string formula, IEnumerable<string> values)
    {
        var list = values.ToList();
        var cache = new C.StringCache(new C.PointCount { Val = (uint)list.Count });
        for (var i = 0; i < list.Count; i++)
        {
            cache.AppendChild(new C.StringPoint(new C.NumericValue(list[i])) { Index = (uint)i });
        }
        return new C.StringReference(new C.Formula(formula), cache);
    }

    /// <summary>A number reference whose cache matches the embedded workbook cell for cell (blanks left out).</summary>
    private static C.NumberReference NumberReference(string formula, IEnumerable<double> values, string format)
    {
        var list = values.ToList();
        var cache = new C.NumberingCache(new C.FormatCode(format), new C.PointCount { Val = (uint)list.Count });
        for (var i = 0; i < list.Count; i++)
        {
            if (!double.IsNaN(list[i]))
            {
                cache.AppendChild(new C.NumericPoint(new C.NumericValue(ChartData.Number(list[i]))) { Index = (uint)i });
            }
        }
        return new C.NumberReference(new C.Formula(formula), cache);
    }

    private static C.NumberLiteral NumberLiteral(IEnumerable<double> values)
    {
        var list = values.ToList();
        var lit = new C.NumberLiteral(new C.FormatCode("General"), new C.PointCount { Val = (uint)list.Count });
        for (var i = 0; i < list.Count; i++)
        {
            lit.AppendChild(new C.NumericPoint(new C.NumericValue(ChartData.Number(list[i]))) { Index = (uint)i });
        }
        return lit;
    }

    // ------------------------------------------------------------------ styling helpers

    private static readonly M.Fill NoFill = new() { None = new M.NoFill() };
    private static readonly M.Line Gridline = Line(Theme(M.ThemeColor.Tx1, 15_000, 85_000), 9525);
    private static readonly M.Line AxisLine = Line(Theme(M.ThemeColor.Tx1, 25_000, 75_000), 9525);

    private static readonly M.ThemeColor[] Accents =
    [
        M.ThemeColor.Accent1, M.ThemeColor.Accent2, M.ThemeColor.Accent3,
        M.ThemeColor.Accent4, M.ThemeColor.Accent5, M.ThemeColor.Accent6,
    ];

    /// <summary>Office's series color cycle: accents 1–6, then darker (60%), then lighter (80% + 20%).</summary>
    public static M.Color SeriesColor(int index)
    {
        var accent = Accents[index % 6];
        return (index / 6 % 3) switch
        {
            1 => Theme(accent, 60_000),
            2 => Theme(accent, 80_000, 20_000),
            _ => Theme(accent),
        };
    }

    private static M.Color Theme(M.ThemeColor color, int? lumMod = null, int? lumOff = null)
    {
        var c = new M.Color { Theme = color };
        if (lumMod is { } mod)
        {
            c.LumMod = mod;
        }
        if (lumOff is { } off)
        {
            c.LumOff = off;
        }
        return c;
    }

    private static M.Fill Solid(M.Color color) => new() { Solid = new M.SolidFill { Color = color } };

    private static M.Line Line(M.Color color, long width, string dash = "", bool round = false)
    {
        var line = new M.Line { Width = width, Fill = Solid(color) };
        if (dash.Length > 0)
        {
            line.Dash = dash;
        }
        if (round)
        {
            line.Cap = "rnd";
            line.Join = "round";
        }
        return line;
    }

    private static C.ChartShapeProperties ShapeProperties(M.Fill? fill, M.Line? line)
    {
        var el = new C.ChartShapeProperties();
        if (DrawingMapper.Fill(fill) is { } f)
        {
            el.AppendChild(f);
        }
        if (DrawingMapper.Outline(line) is { } o)
        {
            el.AppendChild(o);
        }
        return el;
    }
}
