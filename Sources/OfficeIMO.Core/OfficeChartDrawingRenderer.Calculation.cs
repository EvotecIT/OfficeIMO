using System.Globalization;

namespace OfficeIMO.Drawing;

public static partial class OfficeChartDrawingRenderer {
    // Boxes, bins and automatic widths follow the PowerPoint exports of Sources/OfficeIMO.TestAssets/Documents/Charts/Office2016.
    private const int MaximumBins = 2000;
    private const double BoxShare = 0.92D, BoxCapShare = 0.3D, BoxMeanSize = 6D, BoxPointSize = 2.86D;

    /// <summary>
    /// Turns the stored values of a funnel, histogram, Pareto or box and whisker chart into bars, a line or boxes, so axes,
    /// labels and legends need no special cases. A funnel without a calculation, a treemap and a sunburst chart are drawn on their own.
    /// </summary>
    private static OfficeChartSnapshot ApplyCalculation(OfficeChartSnapshot snapshot) {
        OfficeChartCalculation? calculation = snapshot.Layout.PlotDetails?.Calculation;
        if (calculation == null) {
            if (IsHierarchyChart(snapshot.ChartType) && snapshot.Data.Series.Count > 1)
                ReportRenderApproximation(snapshot.Name, "Only the first series of a " + snapshot.ChartType.ToString().ToLowerInvariant() + " chart is drawn.");
            if (snapshot.ChartType is not (OfficeChartType.Histogram or OfficeChartType.Pareto or OfficeChartType.BoxWhisker)) return snapshot;
            calculation = new OfficeChartCalculation(snapshot.ChartType) {
                Binning = snapshot.ChartType == OfficeChartType.Histogram ? new OfficeChartBinning() : null
            };
            snapshot = snapshot.WithLayout(snapshot.Layout with {
                BarGapWidthPercent = GapOr(snapshot.Layout, snapshot.ChartType == OfficeChartType.BoxWhisker ? 100 : 0), BarOverlapPercent = 0
            });
        }
        if (snapshot.Data.Series.Count == 0) return snapshot;
        // The second series of a Pareto chart can be its line, which is calculated.
        int drawn = calculation.Kind == OfficeChartType.BoxWhisker ? snapshot.Data.Series.Count
            : calculation.Kind == OfficeChartType.Pareto && snapshot.Data.Series.Count > 1 && snapshot.Data.Series[1].ChartType == OfficeChartType.Line ? 2 : 1;
        if (snapshot.Data.Series.Count > drawn)
            ReportRenderApproximation(snapshot.Name, "Only the first series of a " + calculation.Kind.ToString().ToLowerInvariant() + " chart is drawn.");
        OfficeChartLayout layout = snapshot.Layout with {
            BlankDisplay = OfficeChartBlankDisplay.Gap, VaryColorsByPoint = false,
            PlotDetails = (snapshot.Layout.PlotDetails ?? new OfficeChartPlotDetails()) with { Calculation = null }
        };
        return calculation.Kind switch {
            OfficeChartType.Funnel => CreateFunnelBars(snapshot, layout),
            OfficeChartType.BoxWhisker => CreateBoxes(snapshot, layout, calculation),
            // The names and values stay as they are; the renderer builds the nodes.
            OfficeChartType.Treemap or OfficeChartType.Sunburst => snapshot.WithLayout(layout with {
                PlotDetails = layout.PlotDetails! with { Calculation = calculation } }).WithData(calculation.Kind, snapshot.Data),
            _ => CreateBins(snapshot, layout, calculation)
        };
    }

    // A layout that leaves the gap at its default gets the one of the chart.
    private static int GapOr(OfficeChartLayout layout, int usual) => layout.BarGapWidthPercent == DefaultGap ? usual : layout.BarGapWidthPercent;

    private static readonly int DefaultGap = new OfficeChartLayout().BarGapWidthPercent;

    // What the values mean stays when a caller replaces the layout.
    private static OfficeChartLayout KeepCalculation(OfficeChartLayout stored, OfficeChartLayout replacement) =>
        stored.PlotDetails is { Calculation: { } calculation } && replacement.PlotDetails?.Calculation == null
            ? replacement with {
                BarGapWidthPercent = GapOr(replacement, stored.BarGapWidthPercent), ReverseCategoryAxis = calculation.Kind == OfficeChartType.Funnel || replacement.ReverseCategoryAxis,
                DataLabelPosition = calculation.Kind == OfficeChartType.Funnel ? OfficeChartDataLabelPosition.Center : replacement.DataLabelPosition,
                PlotDetails = (replacement.PlotDetails ?? new OfficeChartPlotDetails()) with {
                    Calculation = calculation,
                    CategoryLevels = IsHierarchyChart(calculation.Kind) ? stored.PlotDetails.CategoryLevels : replacement.PlotDetails?.CategoryLevels
                }
            } : replacement;

    // Bars on an axis without a line of its own, each as far from the left as from the right.
    private static OfficeChartSnapshot CreateFunnelBars(OfficeChartSnapshot snapshot, OfficeChartLayout layout) {
        OfficeSeries stages = snapshot.Data.Series[0];
        double[] values = stages.Values.Select(value => IsFiniteChartValue(value) && value > 0D ? value : double.NaN).ToArray();
        double widest = values.Where(IsFiniteChartValue).DefaultIfEmpty(1D).Max();
        double[] starts = values.Select(value => IsFiniteChartValue(value) ? (widest - value) / 2D : 0D).ToArray();
        layout = layout with {
            BarOverlapPercent = 100, HorizontalAxisMinimum = 0D, HorizontalAxisMaximum = widest, HorizontalAxisMajorUnit = null, HorizontalAxisMinorUnit = null,
            HorizontalAxisLogBase = null, ReverseHorizontalValueAxis = false, PlotDetails = layout.PlotDetails! with { FitsLabelsInBars = true }
        };
        return snapshot.WithLayout(layout).WithData(OfficeChartType.BarStacked, new OfficeChartData(snapshot.Data.Categories,
            new[] { stages.WithStackedSteps(values, starts, values, OfficeChartType.BarStacked) }));
    }

    private static OfficeChartSnapshot CreateBins(OfficeChartSnapshot snapshot, OfficeChartLayout layout, OfficeChartCalculation calculation) {
        OfficeSeries source = snapshot.Data.Series[0];
        List<(string Name, double Value)> columns = calculation.Binning is { } binning
            ? CountValues(source, binning, layout, snapshot.Name) : AddUpNames(snapshot.Data.Categories, source.Values);
        bool pareto = calculation.Kind == OfficeChartType.Pareto;
        if (pareto) columns = columns.Where(column => column.Value >= 0D).OrderByDescending(column => column.Value).ToList();
        if (columns.Count == 0) columns.Add((string.Empty, double.NaN));
        var series = new List<OfficeSeries> {
            source.WithCalculatedValues(columns.Select(column => column.Value).ToArray(), keepFormat: calculation.Binning == null) with {
                ChartType = OfficeChartType.ColumnClustered, AxisGroup = OfficeChartAxisGroup.Primary
            }
        };
        if (pareto) {
            OfficeSeries line = (snapshot.Data.Series.Count > 1 && snapshot.Data.Series[1].ChartType == OfficeChartType.Line ? snapshot.Data.Series[1] : calculation.Line) ??
                new OfficeSeries(string.Empty, new[] { 0D }) { Color = GetSeriesColor(snapshot.Style, 1) };
            // Shares of the largest value keep the sum finite.
            double largest = columns.Max(column => column.Value), sum = 0D;
            double total = largest > 0D ? columns.Sum(column => column.Value / largest) : 0D;
            series.Add(line.WithCalculatedValues(columns.Select(column => total > 0D ? Math.Min(1D, (sum += column.Value / largest) / total) : double.NaN).ToArray(), keepFormat: false) with {
                ChartType = OfficeChartType.Line, AxisGroup = OfficeChartAxisGroup.Secondary, ShowInLegend = false, ShowMarkers = false, PointStyles = null
            });
            layout = layout with { SecondaryValueAxis = layout.SecondaryValueAxis ?? new OfficeChartValueAxisLayout(0D, 1D, 0.1D, numberFormat: "0%") };
        }
        layout = layout with { PlotDetails = layout.PlotDetails! with { CategoryFormats = null, CategoryLevels = null, DateAxis = null } };
        return snapshot.WithLayout(layout).WithData(OfficeChartType.ColumnClustered, new OfficeChartData(columns.Select(column => column.Name).ToArray(), series));
    }

    /// <summary>The sums of the values with equal names, in the order the names first appear.</summary>
    private static List<(string Name, double Value)> AddUpNames(IReadOnlyList<string> names, IReadOnlyList<double> values) {
        var places = new Dictionary<string, int>(StringComparer.Ordinal);
        var sums = new List<(string Name, double Value)>();
        for (int index = 0; index < names.Count && index < values.Count; index++) {
            if (!places.TryGetValue(names[index], out int place)) {
                places.Add(names[index], place = sums.Count);
                sums.Add((names[index], 0D));
            }
            if (IsFiniteChartValue(values[index])) sums[place] = (names[index], Math.Max(-1E300D, Math.Min(1E300D, sums[place].Value + values[index])));
        }
        return sums;
    }

    private static List<(string Name, double Value)> CountValues(OfficeSeries series, OfficeChartBinning binning, OfficeChartLayout layout, string? name) {
        double[] values = series.Values.Where(IsFiniteChartValue).ToArray();
        var bins = new List<(string Name, double Value)>();
        if (values.Length == 0) return bins;
        double start = binning.Underflow ?? values.Min(), end = binning.Overflow ?? values.Max();
        // Halves keep the distance of the largest numbers finite.
        double width = binning.Width ?? (binning.Count is int parts ? (end / 2D - start / 2D) / parts * 2D : GetAutomaticBinWidth(values));
        if (!IsFiniteChartValue(width) || width <= 0D) width = 5D;
        // Adding up widths leaves digits behind that no value has, so a value this close to an edge lies on it.
        double nearness = Math.Min(width * 1E-3D, Math.Max(Math.Abs(start), Math.Abs(end)) * 1E-14D);
        double From(int bin) => (start / 2D + bin * (width / 2D)) * 2D;
        bool Reaches(double value, double edge) => value >= edge - nearness;
        bool Exceeds(double value, double edge) => value > edge + nearness;
        bool Below(double value) => binning.Underflow is double low && (binning.LeftClosed ? value < low : value <= low);
        bool Above(double value) => binning.Overflow is double high && (binning.LeftClosed ? value >= high : value > high);
        // Limits without room between them still leave a bin for the values on the edge.
        double needed = end > start ? (end / 2D - start / 2D) / width * 2D : 0D;
        int count = end < start ? 0 : (int)Math.Max(1D, Math.Min(MaximumBins + 1D, Math.Ceiling(needed)));
        if (count > 1 && !Exceeds(end, From(count - 1))) count--;
        else if (count > 0 && Exceeds(end, From(count))) count++;
        if (count > MaximumBins) {
            count = MaximumBins;
            ReportRenderApproximation(name ?? string.Empty, "The histogram has more than " + MaximumBins.ToString(CultureInfo.InvariantCulture) + " bins and is drawn with wider ones.");
            width = (end / 2D - start / 2D) / count * 2D;
            nearness = Math.Min(nearness, width * 1E-3D);
        }
        var counts = new int[count];
        int below = 0, above = 0;
        foreach (double value in values) {
            if (Below(value)) below++;
            else if (Above(value)) above++;
            else if (count > 0) {
                // A value on the edge of two bins belongs to the one that is closed there.
                int bin = (int)Math.Max(0D, Math.Min(count - 1, Math.Floor((value / 2D - start / 2D) / width * 2D)));
                bool Follows(int edge) => binning.LeftClosed ? Reaches(value, From(edge)) : Exceeds(value, From(edge));
                if (bin > 0 && !Follows(bin)) bin--;
                else if (bin < count - 1 && Follows(bin + 1)) bin++;
                counts[bin]++;
            }
        }
        if (binning.Underflow is double lower) bins.Add(((binning.LeftClosed ? "< " : "\u2264 ") + Edge(lower), below));
        for (int bin = 0; bin < count; bin++) {
            double from = From(bin), to = From(bin + 1);
            bool first = bin == 0 && binning.Underflow == null, last = bin == count - 1;
            if (last && (binning.Overflow != null || binning.Count != null && end > start)) to = end;
            bins.Add(((binning.LeftClosed || first ? "[" : "(") + Edge(from) + ", " + Edge(to) + (binning.LeftClosed && !(last && binning.Overflow == null) ? ")" : "]"), counts[bin]));
        }
        if (binning.Overflow is double upper) bins.Add(((binning.LeftClosed ? "\u2265 " : "> ") + Edge(upper), above));
        return bins;

        string Edge(double value) => FormatAxisValue(double.Parse(value.ToString("G15", CultureInfo.InvariantCulture), CultureInfo.InvariantCulture),
            layout, percentDefault: false, series.LineDetails?.ValueFormats?.Shared ?? "General");
    }

    /// <summary>Scott's rule, rounded to two digits and at most two decimals; 5 when that leaves nothing.</summary>
    private static double GetAutomaticBinWidth(double[] values) {
        double mean = 0D, squares = 0D, largest = values.Max(Math.Abs);
        if (values.Length < 2 || largest <= 0D) return 5D;
        for (int index = 0; index < values.Length; index++) {
            double value = values[index] / largest, difference = value - mean;
            mean += difference / (index + 1);
            squares += difference * (value - mean);
        }
        double width = 3.49D * Math.Sqrt(squares / (values.Length - 1)) * largest / Math.Pow(values.Length, 1D / 3D);
        if (!IsFiniteChartValue(width) || width <= 0D) return 5D;
        int decimals = 1 - (int)Math.Floor(Math.Log10(width));
        if (decimals < 0) {
            double unit = Math.Pow(10D, -decimals);
            return Math.Round(width / unit) * unit;
        }
        width = Math.Round(width, Math.Min(2, decimals));
        return width > 0D ? width : 5D;
    }

    private static OfficeChartSnapshot CreateBoxes(OfficeChartSnapshot snapshot, OfficeChartLayout layout, OfficeChartCalculation calculation) {
        if (HasScale(layout, horizontal: false)) {
            ReportRenderApproximation(snapshot.Name, "The value axis of a box and whisker chart is drawn linear and from the bottom to the top.");
            layout = layout with { VerticalAxisLogBase = null, ReverseVerticalValueAxis = false };
        }
        // The names of the first series group the values of all series.
        var places = new Dictionary<string, int>(StringComparer.Ordinal);
        var names = new List<string>();
        var groups = new int[snapshot.Data.Categories.Count];
        for (int index = 0; index < groups.Length; index++) {
            string name = calculation.Unnamed ? "1" : snapshot.Data.Categories[index];
            if (!places.TryGetValue(name, out groups[index])) {
                places.Add(name, groups[index] = names.Count);
                names.Add(name);
            }
        }
        var series = new List<OfficeSeries>(snapshot.Data.Series.Count);
        for (int index = 0; index < snapshot.Data.Series.Count; index++) {
            OfficeSeries source = snapshot.Data.Series[index];
            OfficeChartBoxSettings settings = calculation.Boxes is { } stored && index < stored.Count ? stored[index] : new OfficeChartBoxSettings();
            var values = Enumerable.Range(0, names.Count).Select(_ => new List<double>()).ToArray();
            for (int point = 0; point < groups.Length && point < source.Values.Count; point++)
                if (IsFiniteChartValue(source.Values[point])) values[groups[point]].Add(source.Values[point]);
            // The lines of a series follow its outline, or the lines Office gives a series without one.
            OfficeChartPointStyle? lines = source.SeriesStyle?.OutlineColor != null || source.SeriesStyle?.ShowOutline == false ? source.SeriesStyle
                : calculation.BoxLines is { } looks && index < looks.Count ? looks[index] : source.SeriesStyle;
            OfficeChartBox?[] boxes = values.Select(group => CreateBox(group, settings, lines)).ToArray();
            series.Add(source.WithCalculatedValues(boxes.Select(box => box?.Median ?? double.NaN).ToArray(), keepFormat: true) with {
                ChartType = OfficeChartType.ColumnClustered, AxisGroup = OfficeChartAxisGroup.Primary, Boxes = boxes, PointStyles = null
            });
        }
        // The gap is measured in the room of all boxes of a name instead of in one box.
        layout = layout with {
            BarGapWidthPercent = Math.Min(500, layout.BarGapWidthPercent * series.Count), BarOverlapPercent = 0, ShowDataLabels = false,
            PlotDetails = layout.PlotDetails! with { CategoryFormats = null, CategoryLevels = null, DateAxis = null }
        };
        return snapshot.WithLayout(layout).WithData(OfficeChartType.ColumnClustered, new OfficeChartData(names, series));
    }

    private static OfficeChartBox? CreateBox(List<double> values, OfficeChartBoxSettings settings, OfficeChartPointStyle? lines) {
        if (values.Count == 0) return null;
        values.Sort();
        double first = Quartile(0.25D), third = Quartile(0.75D), reach = 1.5D * (third - first);
        List<double> inside = values.Where(value => value >= first - reach && value <= third + reach).ToList();
        double low = inside.Count > 0 ? Math.Min(first, inside[0]) : first, high = inside.Count > 0 ? Math.Max(third, inside[inside.Count - 1]) : third;
        return new OfficeChartBox(low, first, Quartile(0.5D), third, high, values.Sum(value => value / values.Count),
            values.Where(value => value < low || value > high ? settings.Outliers : settings.Points && value > low && value < high).ToList(), settings, lines);

        double Quartile(double share) {
            double place = settings.Inclusive ? share * (values.Count - 1) : share * (values.Count + 1) - 1D;
            place = Math.Max(0D, Math.Min(values.Count - 1, place));
            int lower = (int)Math.Floor(place);
            double rest = place - lower;
            return rest == 0D ? values[lower] : values[lower] * (1D - rest) + values[lower + 1] * rest;
        }
    }

    /// <summary>Draws a box with its whiskers, points and mean, and returns the place of the mean.</summary>
    private static OfficePoint AddBox(OfficeDrawing drawing, OfficeChartBox box, OfficeColor color, OfficeChartPointStyle? style, double left, double width,
        Func<double, double> toY, out OfficeChartPointPlacement rectangle) {
        double center = left + width / 2D, cap = width * BoxCapShare / 2D, top = toY(box.ThirdQuartile), bottom = toY(box.FirstQuartile);
        foreach ((double end, double edge, double value, double quartile) in new[] { (toY(box.High), top, box.High, box.ThirdQuartile), (toY(box.Low), bottom, box.Low, box.FirstQuartile) }) {
            if (value == quartile) continue;
            AddBoxLine(drawing, center - cap, end, center + cap, end, color, box.Lines);
            AddBoxLine(drawing, center, end, center, edge, color, box.Lines);
        }
        AddStyledPointShape(drawing, OfficeShape.Rectangle(width, Math.Max(0.01D, bottom - top)), left, top, color, style, null, 0D);
        foreach (double value in new[] { box.FirstQuartile, box.Median, box.ThirdQuartile })
            AddBoxLine(drawing, left, toY(value), left + width, toY(value), color, box.Lines);
        foreach (double point in box.Points)
            AddStyledPointShape(drawing, OfficeShape.Ellipse(BoxPointSize, BoxPointSize), center - BoxPointSize / 2D, toY(point) - BoxPointSize / 2D, color, style, null, 0D);
        double mean = toY(box.Mean), half = BoxMeanSize / 2D;
        if (box.Settings.MeanMarker) {
            AddBoxLine(drawing, center - half, mean - half, center + half, mean + half, color, box.Lines);
            AddBoxLine(drawing, center - half, mean + half, center + half, mean - half, color, box.Lines);
        }
        rectangle = new OfficeChartPointPlacement(left, top, width, Math.Max(0.01D, bottom - top), string.Empty, string.Empty, null, box.Median);
        return new OfficePoint(center, mean);
    }

    private static void AddBoxLine(OfficeDrawing drawing, double x1, double y1, double x2, double y2, OfficeColor color, OfficeChartPointStyle? style) {
        if (style?.ShowOutline == false) return;
        double left = Math.Min(x1, x2), top = Math.Min(y1, y2);
        AddShape(drawing, OfficeShape.Line(x1 - left, y1 - top, x2 - left, y2 - top), left, top, null, style?.OutlineColor ?? color,
            style?.OutlineWidth?.ToPoints() ?? 0.75D, OfficeStrokeDashStyle.Solid);
    }
}
