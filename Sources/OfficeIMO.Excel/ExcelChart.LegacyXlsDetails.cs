using System.Globalization;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using OfficeIMO.Excel.LegacyXls.Model;
using OfficeIMO.Excel.LegacyXls.Projection;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.Excel.OpenXml.ExcelChartXml;

namespace OfficeIMO.Excel;

// Parts of a chart that an .xls workbook stores as records and the chart markup as elements of a group, series or axis.
public sealed partial class ExcelChart {
    // What follows the lines and bars of a chart group, in schema order.
    private static readonly string[] GroupPartOrder = { "dropLines", "hiLowLines", "upDownBars", "marker", "smooth", "gapDepth", "shape", "serLines", "axId", "extLst" };

    /// <summary>The shape properties of a line that has formatting of its own, or none for an automatic line.</summary>
    private static OfficeXmlNode CreateLegacyLine(OfficeXmlNode owner, LegacyXlsChartLineFormat? line, OfficeLength? exact) {
        if (line == null || line.Automatic || !OfficeColor.TryParse(line.RgbHex, out OfficeColor color)) return default;
        OfficeXmlNode properties = owner.New(C, "spPr");
        if (line.Style == 5) ApplyNoLine(properties);
        else ApplyOptionalLine(properties, color, exact ?? line.Width);
        ApplyLegacyDash(properties.Child(A, "ln"), line.Style);
        return properties;
    }

    private static void ApplyLegacyDash(OfficeXmlNode outline, ushort style) {
        if (style is > 0 and < 5)
            outline.Child(A, "solidFill").InsertAfterSelf(outline.NewVal(A, "prstDash", style switch { 1 => "dash", 2 => "sysDot", 3 => "dashDot", _ => "lgDashDotDot" }));
    }

    /// <summary>Gives the bars of one series another shape than their group has.</summary>
    internal void SetLegacySeriesShape(int seriesIndex, string shape) {
        ApplySeriesByIndex(seriesIndex, (OfficeXmlNode series) => OfficeChartXml.SetOrdered(series, series.NewVal(C, "shape", shape), CBarSerView.Order));
        Save();
    }

    /// <summary>Gives the line of a series, which has a color already, the dashes of the workbook's records.</summary>
    internal void SetLegacySeriesDash(int seriesIndex, ushort style) {
        ApplySeriesByIndex(seriesIndex, (OfficeXmlNode series) => ApplyLegacyDash(series.Child(C, "spPr").Child(A, "ln"), style));
        Save();
    }

    /// <summary>The border and fill of an area; what is automatic stays without formatting.</summary>
    private static OfficeXmlNode CreateLegacyArea(OfficeXmlNode owner, LegacyXlsEditableChart.Look look) =>
        CreateLegacyArea(owner, look, look.Border.Line, look.Border.Width);

    private static OfficeXmlNode CreateLegacyArea(OfficeXmlNode owner, LegacyXlsEditableChart.Look look, LegacyXlsChartLineFormat? line, OfficeLength? width) {
        OfficeXmlNode properties = CreateLegacyLine(owner, line, width);
        bool none = look.HasNoFill;
        if (!none && !OfficeColor.TryParse(look.Fill, out _)) return properties;
        if (properties.IsNone) properties = owner.New(C, "spPr");
        if (none) ApplyNoFill(properties);
        else if (OfficeColor.TryParse(look.Fill, out OfficeColor fill)) ApplySolidFill(properties, fill);
        return properties;
    }

    /// <summary>Gives the chart, its plot area and its legend the borders and fills of the workbook's records.</summary>
    internal void ApplyLegacyAreas(LegacyXlsEditableChart.Look chartArea, LegacyXlsEditableChart.Look plotArea, LegacyXlsEditableChart.Look legend) {
        OfficeXmlNode chart = ChartNode();
        Set(ChartSpaceNode(), chartArea, CChartSpaceView.Order);
        Set(chart.Child(C, "plotArea"), plotArea, CPlotAreaView.Order);
        Set(chart.Child(C, "legend"), legend, CLegendView.Order);
        Save();

        static void Set(OfficeXmlNode owner, LegacyXlsEditableChart.Look look, OfficeXmlChildOrder order) {
            if (owner.IsNone) return;
            OfficeXmlNode properties = CreateLegacyArea(owner, look);
            if (properties.Exists) OfficeChartXml.SetOrdered(owner, properties, order);
        }
    }

    /// <summary>Points a series at the sources of its records, with the values that the cells or the workbook's chart hold.</summary>
    internal void SetLegacySources(int seriesIndex, LegacyXlsEditableChart.SeriesSources sources) {
        ApplySeriesByIndex(seriesIndex, (OfficeXmlNode series) => {
            Replace(series.Child(C, "cat"), sources.Categories, asTexts: true);
            Replace(series.Child(C, "xVal"), sources.Categories);
            Replace(series.Child(C, "val"), sources.Values);
            Replace(series.Child(C, "yVal"), sources.Values);
            Replace(series.Child(C, "bubbleSize"), sources.Sizes);
        });
        Save();

        static void Replace(OfficeXmlNode element, LegacyXlsEditableChart.Source? source, bool asTexts = false) {
            if (element.IsNone) return;
            if (source == null) {
                element.Remove();
                return;
            }
            element.RemoveAllChildElements();
            if (source.Levels != null && source.Formula != null) element.Append(CreateLegacyLevels(element, source.Formula, source.Levels));
            else if (asTexts && source.Formula != null) element.Append(ExcelChartUtils.CreateStringReference(element, source.Formula, source.Texts));
            else if (asTexts) element.Append(ExcelChartUtils.CreateStringLiteral(element, source.Texts ?? Array.Empty<string>()));
            else if (source.Formula != null) element.Append(ExcelChartUtils.CreateNumberReference(element, source.Formula, source.Numbers));
            else element.Append(ExcelChartUtils.CreateNumberLiteral(element, source.Numbers ?? Array.Empty<double>()));
        }
    }

    // The innermost level comes first, and a level names a group only at its first category.
    private static OfficeXmlNode CreateLegacyLevels(OfficeXmlNode parent, string formula, IReadOnlyList<IReadOnlyList<string>> levels) {
        OfficeXmlNode reference = parent.New(C, "multiLvlStrRef");
        reference.Append(reference.NewText(C, "f", formula));
        OfficeXmlNode cache = reference.AppendNew(C, "multiLvlStrCache");
        cache.Append(cache.NewVal(C, "ptCount", (uint)levels[0].Count));
        for (int index = levels.Count - 1; index >= 0; index--) {
            OfficeXmlNode level = cache.AppendNew(C, "lvl");
            for (int point = 0; point < levels[index].Count; point++)
                if (levels[index][point].Length != 0) level.Append(ExcelChartUtils.CreateStringPoint(level, (uint)point, levels[index][point]));
        }
        return reference;
    }

    /// <summary>Gives a chart group the gaps, lines, bars and view settings of the workbook's records.</summary>
    internal void ApplyLegacyGroup(int seriesIndex, LegacyXlsEditableChart.Group group, IReadOnlyList<LegacyXlsEditableChart.Series> members) {
        OfficeXmlNode layer = FindSeriesByPlotOrder(seriesIndex).Parent;
        if (layer.IsNone) return;
        if (members.Count == 1 && layer.LocalName is "barChart" or "bar3DChart" or "bubbleChart") Value("varyColors", group.Varies ? "1" : "0");
        if (group.Kind?.BarOptions is { } bar) {
            // BIFF counts the space between bars: bars that overlap have a negative number.
            int bars = -bar.OverlapPercentage;
            OfficeXmlNode gapWidth = layer.Child(C, "gapWidth");
            Value("gapWidth", Number(bar.GapWidthPercentage));
            OfficeXmlNode overlap = layer.Child(C, "overlap");
            if (overlap.Exists) overlap.SetVal(Number(bars));
            else if (bars != 0 && layer.LocalName == "barChart" && gapWidth.Exists) gapWidth.InsertAfterSelf(layer.NewVal(C, "overlap", Number(bars)));
        }
        if (group.ThreeD is { } view && layer.LocalName != "pie3DChart") {
            if (layer.LocalName == "bar3DChart" && !view.IsClustered && layer.ChildVal(C, "grouping") == "clustered") Value("grouping", "standard");
            Value("gapDepth", Number(Math.Min((int)view.GapWidthPercent, 500)));
            if (layer.LocalName == "bar3DChart") Value("shape", members[0].BarShape);
        }
        if (group.Lines.TryGetValue(0, out LegacyXlsEditableChart.Stroke? drop) && layer.LocalName is "lineChart" or "line3DChart" or "areaChart" or "area3DChart") Lines("dropLines", drop!);
        if (group.Lines.TryGetValue(1, out LegacyXlsEditableChart.Stroke? range) && layer.LocalName is "lineChart" or "stockChart") Lines("hiLowLines", range!);
        if (group.Lines.TryGetValue(2, out LegacyXlsEditableChart.Stroke? connecting) && layer.LocalName is "barChart" or "ofPieChart") Lines("serLines", connecting!);
        if (group.Bars.Count > 0 && layer.LocalName is "lineChart" or "stockChart") {
            OfficeXmlNode bars = layer.New(C, "upDownBars");
            bars.Append(bars.NewVal(C, "gapWidth", Number(Math.Min(Math.Max((int)group.BarGap, 0), 500))));
            for (int index = 0; index < group.Bars.Count; index++) {
                OfficeXmlNode side = bars.AppendNew(C, index == 0 ? "upBars" : "downBars");
                OfficeXmlNode properties = CreateLegacyArea(side, group.Bars[index]);
                if (properties.Exists) side.Append(properties);
            }
            Insert(bars);
        }
        if (layer.LocalName is "pieChart" or "doughnutChart" && group.Kind?.PieFirstAngle is ushort angle)
            OfficeOpenXmlChartRadialLayout.Apply(ChartNode(), new OfficeChartRadialLayout(angle % 360, Math.Min(Math.Max((int)(group.Kind.PieDonutPercentage ?? 50), 10), 90)));
        if (layer.LocalName == "ofPieChart" && group.Kind?.BopPopOptions is { } split) {
            Value("gapWidth", Number(Math.Min(Math.Max((int)split.GapPercent, 0), 500)));
            Value("secondPieSize", Number(Math.Min(Math.Max((int)split.SecondaryPieSizePercent, 5), 200)));
            string kind = split.AutomaticSplit ? "auto" : split.Split switch { 0 => "pos", 1 => "val", 2 => "percent", 3 when group.Split != null => "cust", _ => "auto" };
            Value("splitType", kind);
            if (kind is "auto" or "cust") layer.RemoveChildren(C, "splitPos");
            if (kind == "cust") {
                OfficeXmlNode chosen = layer.New(C, "custSplit");
                foreach (int point in group.Split!.SecondaryDataPointIndexes) chosen.Append(chosen.NewVal(C, "secondPiePt", (uint)point));
                OfficeChartXml.SetOrdered(layer, chosen, COfPieChartView.Order);
            } else if (kind != "auto") Value("splitPos", OfficeXmlViewValues.Format(kind == "pos" ? split.SplitPosition : kind == "val" ? split.SplitValue : split.SplitPercent)!);
        }
        if (layer.LocalName == "bubbleChart" && group.Kind?.ScatterOptions is { } sizes) {
            Value("bubbleScale", Number(Math.Min((int)sizes.BubbleSizeRatio, 300)));
            Value("showNegBubbles", sizes.ShowNegativeBubbles ? "1" : "0");
            Value("sizeRepresents", sizes.BubbleSizeRepresentation == 2 ? "w" : "area");
        }
        if (layer.LocalName == "radarChart")
            Value("radarStyle", group.Kind?.RecordType == 0x1040 ? "filled" : members.Any(series => series.Marker is not { MarkerType: 0 }) ? "marker" : "standard");
        Save();

        static string Number(int value) => value.ToString(CultureInfo.InvariantCulture);

        void Value(string name, string value) {
            OfficeXmlNode child = layer.Child(C, name);
            if (child.Exists) child.SetVal(value);
        }

        void Lines(string name, LegacyXlsEditableChart.Stroke stroke) {
            OfficeXmlNode lines = layer.New(C, name);
            OfficeXmlNode properties = CreateLegacyLine(lines, stroke.Line, stroke.Width);
            if (properties.Exists) lines.Append(properties);
            Insert(lines);
        }

        void Insert(OfficeXmlNode part) {
            layer.RemoveChildren(C, part.LocalName);
            int place = Array.IndexOf(GroupPartOrder, part.LocalName);
            foreach (OfficeXmlNode child in layer.Children()) {
                if (Array.IndexOf(GroupPartOrder, child.LocalName) <= place) continue;
                layer.InsertBefore(part, child);
                return;
            }
            layer.Append(part);
        }
    }

    /// <summary>Shows the chart in depth with the angles and proportions of the workbook's records.</summary>
    internal void ApplyLegacyView(LegacyXlsChart3DOptions options, LegacyXlsEditableChart.Group group, bool isSurface) {
        OfficeXmlNode chart = ChartNode();
        OfficeXmlNode view = chart.New(C, "view3D");
        bool pie = !options.IsNotPieChart;
        // Named settings hold what the record has no room for. A pie is turned by the place of its first slice.
        int elevation = Named(0x4e) ?? options.ElevationDegrees, perspective = Named(0x4d) ?? options.FieldOfViewDegrees;
        int rotation = Named(0x4f) ?? (pie && group.Kind?.PieFirstAngle is > 0 and ushort first ? first : options.RotationDegrees);
        view.Append(view.NewVal(C, "rotX", Math.Min(Math.Max(elevation, -90), 90)));
        if (!options.UsesAutomaticScaling && Named(0x65) == null && options.HeightOrThicknessPercent is >= 5 and <= 500) view.Append(view.NewVal(C, "hPercent", (int)options.HeightOrThicknessPercent));
        view.Append(view.NewVal(C, "rotY", (rotation % 360 + 360) % 360));
        if (options.DepthPercent is >= 20 and <= 2000) view.Append(view.NewVal(C, "depthPercent", (int)options.DepthPercent));
        // A contour is seen straight from above, which a view at right angles can't show.
        view.Append(view.NewVal(C, "rAngAx", !pie && !options.UsesPerspective && !(isSurface && elevation == 90)));
        view.Append(view.NewVal(C, "perspective", Math.Min(Math.Max(perspective, 0), 240)));
        OfficeChartXml.SetOrdered(chart, view, CChartView.Order);
        Save();

        int? Named(ushort tag) => group.View != null && group.View.TryGetValue(tag, out int value) ? value : null;
    }

    /// <summary>Gives the bands of a surface their own colors and lines, counted from the lowest.</summary>
    internal void SetLegacyBands(IReadOnlyDictionary<int, LegacyXlsEditableChart.Look> looks) {
        OfficeXmlNode layer = FindSeriesByPlotOrder(0).Parent;
        if (layer.IsNone || looks.Count == 0) return;
        OfficeXmlNode bands = layer.New(C, "bandFmts");
        foreach (KeyValuePair<int, LegacyXlsEditableChart.Look> look in looks) {
            OfficeXmlNode band = layer.New(C, "bandFmt");
            band.Append(band.NewVal(C, "idx", (uint)look.Key));
            OfficeXmlNode properties = CreateLegacyArea(band, look.Value);
            if (properties.IsNone) continue;
            band.Append(properties);
            bands.Append(band);
        }
        layer.RemoveChildren(C, "bandFmts");
        layer.InsertBefore(bands, layer.Child(C, "axId"));
        Save();
    }

    /// <summary>Titles the axis along which the series of a 3-D chart stand behind each other.</summary>
    internal void SetLegacySeriesAxisTitle(string title) => SetAxisTitle(title, OfficeChartAxisGroup.Primary, AxisKind.Series);

    /// <summary>Leaves entries out of the legend: points or bands by their number, series by theirs, or trendlines by that of the series and their place in it.</summary>
    internal void HideLegacyLegendEntries(IReadOnlyList<ushort> points, ISet<int> series, ISet<(int Series, int Place)> trendlines) {
        OfficeXmlNode chart = ChartNode(), legend = chart.Child(C, "legend");
        if (legend.IsNone || points.Count + series.Count + trendlines.Count == 0) return;
        var entries = OfficeOpenXmlChartLegendEntries.Read(chart);
        if (entries.ListsPoints || entries.ListsBands) OfficeOpenXmlChartLegendEntries.Write(legend, points.Select(point => (uint)point));
        else OfficeOpenXmlChartLegendEntries.Hide(chart, index => series.Contains((int)index), (index, place) => trendlines.Contains(((int)index, place)));
        Save();
    }

    /// <summary>Lists the numbers under the chart, or returns false for a chart without a category axis.</summary>
    internal bool SetLegacyDataTable(LegacyXlsChartDataTableOptions options, LegacyXlsEditableChart.Stroke lines) {
        OfficeXmlNode plot = ChartNode().Child(C, "plotArea");
        if (plot.Child(C, "catAx").IsNone || plot.Child(C, "radarChart").Exists) return false;
        OfficeXmlNode table = plot.New(C, "dTable");
        table.Append(table.NewVal(C, "showHorzBorder", options.HasHorizontalBorders));
        table.Append(table.NewVal(C, "showVertBorder", options.HasVerticalBorders));
        table.Append(table.NewVal(C, "showOutline", options.HasOutlineBorder));
        table.Append(table.NewVal(C, "showKeys", options.ShowSeriesKeys));
        OfficeXmlNode properties = CreateLegacyLine(table, lines.Line, lines.Width);
        if (properties.Exists) table.Append(properties);
        OfficeChartXml.SetOrdered(plot, table, CPlotAreaView.Order);
        Save();
        return true;
    }

    /// <summary>Drops the look the authoring model gives a series of a stock chart, which hides its line.</summary>
    internal void ClearLegacySeriesLook(int seriesIndex, bool marker) {
        ApplySeriesByIndex(seriesIndex, (OfficeXmlNode series) => {
            series.RemoveChildren(C, "spPr");
            if (marker) series.RemoveChildren(C, "marker");
        });
        Save();
    }

    /// <summary>Gives the markers of a series their size and, unless they are automatic, their shape and colors.</summary>
    internal void SetLegacyMarker(int seriesIndex, LegacyXlsChartMarkerFormat marker, OfficeChartMarkerShape? shape, OfficeLength? borderWidth) {
        // Five points are the usual size.
        OfficeLength? size = marker.SizeTwips is >= 40 and <= 1440 and not 100 ? OfficeLength.Points(marker.SizeTwips / 20d) : null;
        if (marker.Automatic && size == null) return;
        ApplySeriesMarkerByIndex(seriesIndex, (OfficeXmlNode node) => {
            ApplyMarker(node, marker.Automatic ? null : shape, size, null, null, null);
            if (marker.Automatic) return;
            node.RemoveChildren(C, "spPr");
            OfficeXmlNode look = node.New(C, "spPr");
            if (marker.InteriorHidden) ApplyNoFill(look);
            else if (OfficeColor.TryParse(marker.BackgroundRgbHex, out OfficeColor fill)) ApplySolidFill(look, fill);
            if (marker.BorderHidden) ApplyNoLine(look);
            else if (OfficeColor.TryParse(marker.ForegroundRgbHex, out OfficeColor border)) ApplyOptionalLine(look, border, borderWidth);
            node.SetOrdered(look, CMarkerView.Order);
        });
        Save();
    }

    /// <summary>Moves the slices of a pie out of its center.</summary>
    internal void SetLegacyExplosions(int seriesIndex, short whole, IReadOnlyDictionary<int, short> points) {
        if (whole <= 0 && points.Count == 0) return;
        ApplySeriesByIndex(seriesIndex, (OfficeXmlNode series) => {
            if (whole > 0) OfficeChartXml.SetOrdered(series, series.NewVal(C, "explosion", (int)whole), CPieSerView.Order);
            foreach (KeyValuePair<int, short> point in points)
                if (point.Value >= 0 && point.Value != whole) OfficeOpenXmlChartExplosions.ApplyPoint(series, (uint)point.Key, point.Value);
        });
        Save();
    }

    /// <summary>Turns on a flag that a bubble series ends with.</summary>
    internal void SetLegacySeriesFlag(int seriesIndex, string name) {
        ApplySeriesByIndex(seriesIndex, (OfficeXmlNode series) => OfficeChartXml.SetOrdered(series, series.NewVal(C, name, true), CBubbleSerView.Order));
        Save();
    }

    /// <summary>Hides the label of one point of a series with labels.</summary>
    internal void DeleteLegacyLabel(int seriesIndex, int pointIndex) {
        ApplySeriesByIndex(seriesIndex, (OfficeXmlNode series) => {
            OfficeXmlNode label = OfficeOpenXmlChartDataLabels.EnsureLabel(series, pointIndex);
            label.RemoveAllChildElements();
            label.Append(label.NewVal(C, "idx", pointIndex));
            label.Append(label.NewVal(C, "delete", true));
        });
        Save();
    }

    /// <summary>Gives the label of one point words of its own.</summary>
    internal void SetLegacyLabelText(int seriesIndex, int pointIndex, string words) {
        ApplySeriesByIndex(seriesIndex, (OfficeXmlNode series) => {
            OfficeXmlNode label = OfficeOpenXmlChartDataLabels.EnsureLabel(series, pointIndex);
            OfficeXmlNode text = label.New(C, "tx");
            OfficeXmlNode rich = text.AppendNew(C, "rich");
            rich.AppendNew(A, "bodyPr");
            rich.AppendNew(A, "p").AppendNew(A, "r").AppendNew(A, "t").SetInnerText(words);
            OfficeChartXml.SetOrdered(label, text, CDLblView.Order);
        });
        Save();
    }

    /// <summary>Adds a trendline to a series that can have one, next to those it has.</summary>
    internal bool AddLegacyTrendline(int seriesIndex, OfficeChartTrendlineType kind, LegacyXlsChartTrendline trend, string? name, LegacyXlsEditableChart.Stroke stroke) {
        bool averages = kind == OfficeChartTrendlineType.MovingAverage, added = false;
        var trendline = new OfficeChartTrendline(kind, trend.OrderOrPeriod, trend.OrderOrPeriod, trend.ShowsEquation, trend.ShowsRSquared, intercept: averages ? null : trend.Intercept) {
            Forward = Forecast(trend.Forward), Backward = Forecast(trend.Backward)
        };
        ApplySeriesByIndex(seriesIndex, (OfficeXmlNode series) => {
            // Excel draws none in depth or over stacked series.
            if (!IsTrendlineSupportedSeries(series) || series.Parent.LocalName.IndexOf("3D", StringComparison.Ordinal) >= 0
                || series.Parent.ChildVal(C, "grouping") is "stacked" or "percentStacked") return;
            // The shared writer replaces the trendlines of a series; a file can hold several.
            OfficeXmlNode[] earlier = series.Children(C, "trendline").ToList().Select(item => item.Clone()).ToArray();
            OfficeOpenXmlChartTrendlines.Write(series, trendline);
            OfficeXmlNode line = series.Child(C, "trendline"), first = line.FirstChild;
            if (!string.IsNullOrWhiteSpace(name)) line.InsertBefore(line.NewText(C, "name", name!), first);
            OfficeXmlNode properties = CreateLegacyLine(line, stroke.Line, stroke.Width);
            if (properties.Exists) line.InsertBefore(properties, first);
            foreach (OfficeXmlNode item in earlier) series.InsertBefore(item, line);
            added = true;
        });
        if (added) Save();
        return added;

        double Forecast(double value) => !averages && value > 0D && !double.IsInfinity(value) ? value : 0D;
    }

    /// <summary>Gives error bars the line of the workbook's records, with its dashes.</summary>
    internal void SetLegacyErrorBarLook(int seriesIndex, bool horizontal, LegacyXlsEditableChart.Stroke stroke) {
        ApplySeriesByIndex(seriesIndex, (OfficeXmlNode series) => {
            foreach (OfficeXmlNode bars in series.Children(C, "errBars").ToList()) {
                if ((bars.ChildVal(C, "errDir") == "x") != horizontal) continue;
                OfficeXmlNode properties = CreateLegacyLine(bars, stroke.Line, stroke.Width);
                if (properties.IsNone) continue;
                bars.RemoveChildren(C, "spPr");
                bars.Append(properties);
            }
        });
        Save();
    }

    /// <summary>Gives an axis a number format of its own.</summary>
    internal void SetLegacyAxisNumberFormat(OfficeChartAxisGroup group, ushort axis, string code) {
        OfficeXmlNode plot = ChartNode().Child(C, "plotArea");
        OfficeXmlNode found = FindLegacyAxis(plot, group, axis);
        if (found.Exists) found.Child(C, "numFmt").Attr("formatCode", code).Attr("sourceLinked", false);
        Save();
    }

    /// <summary>Counts the dates of the chart from 1904, like its workbook.</summary>
    internal void SetLegacy1904Dates() {
        ChartSpaceNode().Child(C, "date1904").SetVal("1");
        Save();
    }

    private static OfficeXmlNode FindLegacyAxis(OfficeXmlNode plot, OfficeChartAxisGroup group, ushort type) =>
        plot.Child(C, "catAx").IsNone && plot.Child(C, "dateAx").IsNone
            ? group == OfficeChartAxisGroup.Secondary ? OfficeXmlNode.None : type == 0 ? ResolveScatterXAxis(plot) : ResolveScatterYAxis(plot)
            : ResolveAxis(plot, group, type == 0 ? AxisKind.Category : AxisKind.Value);

    /// <summary>Makes a category axis a date axis. Returns false when limits counted in years stay automatic.</summary>
    internal bool SetLegacyDateAxis(OfficeChartAxisGroup group, LegacyXlsChartAxisExtension dates) {
        OfficeXmlNode plot = ChartNode().Child(C, "plotArea");
        OfficeXmlNode category = plot.Exists ? ResolveCategoryAxis(plot, group) : default;
        if (category.IsNone || plot.Child(C, "radarChart").Exists) return true;
        string? id = category.ChildVal(C, "axId");
        OfficeXmlNode axis = PromoteCategoryAxisToDateAxis(plot, category);
        Set("auto", dates.AutoDateAxis ? "1" : "0");
        if (!dates.AutoBase) Set("baseTimeUnit", Unit(dates.BaseUnit));
        if (!dates.AutoMajor && dates.MajorInterval > 0) {
            Set("majorUnit", dates.MajorInterval.ToString(CultureInfo.InvariantCulture));
            Set("majorTimeUnit", Unit(dates.MajorUnit));
        }
        if (!dates.AutoMinor && dates.MinorInterval > 0) {
            Set("minorUnit", dates.MinorInterval.ToString(CultureInfo.InvariantCulture));
            Set("minorTimeUnit", Unit(dates.MinorUnit));
        }
        bool isRead = dates.BaseUnit is 0 or 1;
        double? minimum = dates.AutoMinimum ? null : Limit(dates.MinimumDate), maximum = dates.AutoMaximum ? null : Limit(dates.MaximumDate);
        if (minimum == null || maximum == null || minimum < maximum) ApplyAxisScale(axis, minimum, maximum, null, null, null, null, null);
        if (!dates.AutoCrossing && Limit(dates.CrossingDate) is double crossing) ApplyAxisCrossing(ResolveValueAxis(plot, group), OfficeChartAxisCrossingPosition.AutoZero, crossing);

        // A date axis places its points by the numbers of the cells.
        foreach (OfficeXmlNode categories in plot.Descendants(C, "cat").ToList()) {
            if (!categories.Parent.Parent.Children(C, "axId").ToList().Any(item => item.Attribute("val") == id)) continue;
            OfficeXmlNode reference = categories.Child(C, "strRef");
            if (reference.IsNone) continue;
            string formula = reference.ChildText(C, "f") ?? "";
            IReadOnlyList<double>? numbers = null;
            try {
                if (HostWorksheet is { } sheet) numbers = ExcelChartRangeSeries.ResolveNumbers(sheet, formula, nameof(dates)).Values;
            } catch (ArgumentException) {
                // A name or several areas: the numbers come with the file's own.
            }
            numbers ??= reference.Child(C, "strCache").Children(C, "pt").ToList().Select(point =>
                double.TryParse(point.ChildText(C, "v"), NumberStyles.Float, CultureInfo.InvariantCulture, out double number) ? number : double.NaN).ToArray();
            reference.ReplaceWith(ExcelChartUtils.CreateNumberReference(categories, formula, numbers));
        }
        Save();
        return isRead || dates.AutoMinimum && dates.AutoMaximum && dates.AutoCrossing;

        void Set(string name, string value) => OfficeChartXml.SetOrdered(axis, axis.NewVal(C, name, value), CDateAxView.Order);

        // Limits are counted in the units of the axis, and months from the first one of the workbook's date system.
        double? Limit(ushort value) => dates.BaseUnit switch {
            0 => value,
            1 => ExcelDateSystemConverter.ToSerial(new DateTime((_document.DateSystem == ExcelDateSystem.NineteenFour ? 1904 : 1900) + value / 12, value % 12 + 1, 1), _document.DateSystem),
            _ => null
        };

        static string Unit(ushort unit) => unit switch { 1 => "months", 2 => "years", _ => "days" };
    }

    /// <summary>Plots the series in this order; the list names them by their present places.</summary>
    internal void SetLegacySeriesOrder(IReadOnlyList<int> order) {
        List<OfficeXmlNode> series = GetSeriesInPlotOrder();
        for (int place = 0; place < order.Count; place++) series[order[place]].Child(C, "order").SetVal(place.ToString(CultureInfo.InvariantCulture));
        Save();
    }
}
