using System.Globalization;

namespace OfficeIMO.Drawing;

public static partial class OfficeChartDrawingRenderer {
    // Boxes, bins and automatic widths follow the PowerPoint exports of Sources/OfficeIMO.TestAssets/Documents/Charts/Office2016.
    private const int MaximumBins = 2000;
    private const double BoxShare = 0.92D, BoxCapShare = 0.3D, BoxMeanSize = 6D, BoxPointSize = 2.86D;
    // The distance between the columns of a bin or name, in percent of a column.
    private const int BinColumnDistance = 21;

    /// <summary>
    /// Turns the stored values of a funnel, histogram, Pareto or box and whisker chart into bars, a line or boxes, so axes,
    /// labels and legends need no special cases. A single funnel without a calculation, a treemap and a sunburst chart are drawn on their own.
    /// </summary>
    private static OfficeChartSnapshot ApplyCalculation(OfficeChartSnapshot snapshot) {
        OfficeChartCalculation? calculation = snapshot.Layout.PlotDetails?.Calculation;
        if (calculation == null) {
            // One funnel keeps its slanted stages. Several lie over each other as in Office.
            if (snapshot.ChartType == OfficeChartType.Funnel && snapshot.Data.Series.Count > 1)
                return CreateFunnelBars(snapshot with { Style = snapshot.Style with { ShowGridlines = false } }, snapshot.Layout with {
                    BlankDisplay = OfficeChartBlankDisplay.Gap, VaryColorsByPoint = false, BarGapWidthPercent = GapOr(snapshot.Layout, 6), ReverseCategoryAxis = true,
                    DataLabelPosition = OfficeChartDataLabelPosition.Center, ShowValueAxis = false, ShowCategoryAxisLine = false, PlotDetails = snapshot.Layout.PlotDetails ?? new OfficeChartPlotDetails()
                });
            if (snapshot.ChartType is not (OfficeChartType.Histogram or OfficeChartType.Pareto or OfficeChartType.BoxWhisker)) return snapshot;
            calculation = new OfficeChartCalculation(snapshot.ChartType) {
                Binning = snapshot.ChartType == OfficeChartType.Histogram ? new OfficeChartBinning() : null
            };
            snapshot = snapshot.WithLayout(snapshot.Layout with {
                BarGapWidthPercent = GapOr(snapshot.Layout, snapshot.ChartType == OfficeChartType.BoxWhisker ? 100 : 0), BarOverlapPercent = 0
            });
        }
        if (snapshot.Data.Series.Count == 0) return snapshot;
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
                    Calculation = calculation with { LabelsCountBoxes = true },
                    CategoryLevels = IsHierarchyChart(calculation.Kind) || calculation.Kind is OfficeChartType.Pareto or OfficeChartType.Histogram ? stored.PlotDetails.CategoryLevels : replacement.PlotDetails?.CategoryLevels
                }
            } : replacement;

    // Bars on an axis without a line of its own, each as far from the left as from the right. Several series lie over each other,
    // and the largest value of each fills the plot.
    private static OfficeChartSnapshot CreateFunnelBars(OfficeChartSnapshot snapshot, OfficeChartLayout layout) {
        double widest = 0D;
        var series = new List<OfficeSeries>(snapshot.Data.Series.Count);
        foreach (OfficeSeries stages in snapshot.Data.Series) {
            double[] values = stages.Values.Select(value => IsFiniteChartValue(value) && value > 0D ? value : double.NaN).ToArray();
            double largest = values.Where(IsFiniteChartValue).DefaultIfEmpty(1D).Max();
            if (series.Count == 0) widest = largest;
            double[] sizes = series.Count == 0 ? values : values.Select(value => value / largest * widest).ToArray();
            series.Add(stages.WithStackedSteps(sizes, sizes.Select(size => IsFiniteChartValue(size) ? (widest - size) / 2D : 0D).ToArray(), values, OfficeChartType.BarStacked));
        }
        layout = layout with {
            BarOverlapPercent = 100, HorizontalAxisMinimum = 0D, HorizontalAxisMaximum = widest, HorizontalAxisMajorUnit = null, HorizontalAxisMinorUnit = null,
            HorizontalAxisLogBase = null, ReverseHorizontalValueAxis = false, PlotDetails = layout.PlotDetails! with { FitsLabelsInBars = true }
        };
        return snapshot.WithLayout(layout).WithData(OfficeChartType.BarStacked, new OfficeChartData(snapshot.Data.Categories, series));
    }

    private static OfficeChartSnapshot CreateBins(OfficeChartSnapshot snapshot, OfficeChartLayout layout, OfficeChartCalculation calculation) {
        bool pareto = calculation.Kind == OfficeChartType.Pareto;
        // The lines of a Pareto chart are calculated, so only their look counts.
        bool IsLine(OfficeSeries item, int index) => pareto && index > 0 && item.ChartType == OfficeChartType.Line;
        List<OfficeSeries> sources = snapshot.Data.Series.Where((item, index) => !IsLine(item, index)).ToList();
        IReadOnlyList<OfficeSeries> looks = snapshot.Data.Series.Where(IsLine).ToList();
        if (looks.Count == 0) looks = calculation.Lines ?? looks;
        // Every series has columns of its own. They stand beside each other by position, under the names of the first.
        IReadOnlyList<string> grouped = GetOutermostNames(snapshot.Data.Categories, layout.PlotDetails!.CategoryLevels);
        List<List<(string Name, double Value)>> columns = sources.Select((source, index) => {
            List<(string Name, double Value)> own = calculation.GetBinning(index) is { } binning
                ? CountValues(source, binning, layout, snapshot.Name) : AddUpNames(calculation.Names.TryGetValue(index, out OfficeChartSeriesNames? given) ? GetOutermostNames(given.Names, given.Levels) : grouped, TrimEnd(source.Values, index == 0 ? grouped : null));
            return pareto ? own.Where(column => column.Value >= 0D).OrderByDescending(column => column.Value).ToList() : own;
        }).ToList();
        int count = Math.Max(1, columns.Max(own => own.Count));
        string[] names = Enumerable.Range(0, count).Select(index => index < columns[0].Count ? columns[0][index].Name
            : calculation.GetBinning(0) != null && columns[0].Count > 0 ? (index + 1).ToString(CultureInfo.InvariantCulture) : string.Empty).ToArray();
        double[] Fill(IEnumerable<double> values) {
            double[] filled = values.ToArray();
            return filled.Concat(Enumerable.Repeat(double.NaN, count - filled.Length)).ToArray();
        }
        var series = new List<OfficeSeries>();
        for (int index = 0; index < sources.Count; index++)
            series.Add(sources[index].WithCalculatedValues(Fill(columns[index].Select(column => column.Value)), keepFormat: calculation.GetBinning(index) == null) with {
                ChartType = OfficeChartType.ColumnClustered, AxisGroup = OfficeChartAxisGroup.Primary,
                Color = sources[index].Color ?? (pareto && index > 0 ? GetSeriesColor(snapshot.Style, 2 * index) : null)
            });
        if (sources.Count > 1) {
            // The gap is measured in the room of all columns of a name instead of in one column.
            double room = sources.Count + (sources.Count - 1) * BinColumnDistance / 100D;
            layout = layout with { BarGapWidthPercent = (int)Math.Min(500D, Math.Round(layout.BarGapWidthPercent * room)), BarOverlapPercent = -BinColumnDistance };
        }
        if (pareto) {
            for (int index = 0; index < sources.Count; index++) {
                OfficeSeries line = index < looks.Count ? looks[index] : new OfficeSeries(string.Empty, new[] { 0D }) { Color = GetSeriesColor(snapshot.Style, 2 * index + 1) };
                // Shares of the largest value keep the sum finite.
                double largest = columns[index].Select(column => column.Value).DefaultIfEmpty(0D).Max(), sum = 0D;
                double total = largest > 0D ? columns[index].Sum(column => column.Value / largest) : 0D;
                series.Add(line.WithCalculatedValues(Fill(columns[index].Select(column => total > 0D ? Math.Min(1D, (sum += column.Value / largest) / total) : double.NaN)), keepFormat: false) with {
                    ChartType = OfficeChartType.Line, AxisGroup = OfficeChartAxisGroup.Secondary, ShowInLegend = false, ShowMarkers = false, PointStyles = null
                });
            }
            layout = layout with { SecondaryValueAxis = layout.SecondaryValueAxis ?? new OfficeChartValueAxisLayout(0D, 1D, 0.1D, numberFormat: "0%"), PlotDetails = layout.PlotDetails! with { ParetoSeries = sources.Count } };
        }
        if (looks.Count > 0) {
            // The lines may stand between the columns in the chart data.
            int[] places = Enumerable.Range(0, snapshot.Data.Series.Count).OrderBy(index => IsLine(snapshot.Data.Series[index], index)).ToArray();
            layout = MoveLabels(layout, place => place >= 0 && place < places.Length ? Array.IndexOf(places, place) : place);
        }
        layout = layout with { PlotDetails = layout.PlotDetails! with { CategoryFormats = null, CategoryLevels = null, DateAxis = null, NameHeight = snapshot.Height.ToPoints() } };
        return snapshot.WithLayout(layout).WithData(OfficeChartType.ColumnClustered, new OfficeChartData(names, series));
    }

    private static OfficeChartLayout MoveLabels(OfficeChartLayout layout, Func<int, int> move) => layout with {
        DataLabelSeriesIndexes = layout.DataLabelSeriesIndexes?.Select(move).ToArray(),
        DataLabelPointIndexes = layout.DataLabelPointIndexes?.ToDictionary(entry => move(entry.Key), entry => entry.Value),
        HiddenDataLabelPointIndexes = layout.HiddenDataLabelPointIndexes?.ToDictionary(entry => move(entry.Key), entry => entry.Value),
        DataLabelOverrides = layout.DataLabelOverrides?.ToDictionary(entry => (move(entry.Key.Series), entry.Key.Point), entry => entry.Value)
    };

    // Of nested names Office adds up the values of the outermost ones. A row without one does not belong to the name above it.
    private static IReadOnlyList<string> GetOutermostNames(IReadOnlyList<string> names, OfficeChartCategoryLevels? levels) {
        if (levels is not { Outer.Count: > 0 }) return names;
        string[] outer = Enumerable.Repeat(string.Empty, names.Count).ToArray();
        foreach (OfficeChartCategoryGroup group in levels.Outer[levels.Outer.Count - 1])
            if (group.Start < outer.Length) outer[group.Start] = group.Name;
        return outer;
    }

    // A shorter series has no columns past its end; the first one keeps those with a name.
    private static List<double> TrimEnd(IReadOnlyList<double> values, IReadOnlyList<string>? names) =>
        values.Take(Enumerable.Range(1, values.Count).LastOrDefault(length => IsFiniteChartValue(values[length - 1]) || names != null && length <= names.Count && names[length - 1].Length > 0)).ToList();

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
            int labels = 0;
            OfficeChartBox?[] boxes = values.Select(group => {
                OfficeChartBox? box = CreateBox(group, settings, lines, calculation.Boxes == null || calculation.LabelsCountBoxes ? null : labels);
                if (box != null) labels += box.Count + 4;
                return box;
            }).ToArray();
            series.Add(source.WithCalculatedValues(boxes.Select(box => box?.Median ?? double.NaN).ToArray(), keepFormat: true) with {
                ChartType = OfficeChartType.ColumnClustered, AxisGroup = OfficeChartAxisGroup.Primary, Boxes = boxes, PointStyles = null
            });
        }
        // The gap is measured in the room of all boxes of a name instead of in one box.
        layout = layout with {
            BarGapWidthPercent = Math.Min(500, layout.BarGapWidthPercent * series.Count), BarOverlapPercent = 0,
            PlotDetails = layout.PlotDetails! with { CategoryFormats = null, CategoryLevels = null, DateAxis = null, HeadroomFromSpan = true, NameHeight = snapshot.Height.ToPoints() }
        };
        return snapshot.WithLayout(layout).WithData(OfficeChartType.ColumnClustered, new OfficeChartData(names, series));
    }

    private static OfficeChartBox? CreateBox(List<double> values, OfficeChartBoxSettings settings, OfficeChartPointStyle? lines, int? firstLabel) {
        if (values.Count == 0) return null;
        values.Sort();
        double first = Quartile(0.25D), third = Quartile(0.75D), reach = 1.5D * (third - first);
        int lowest = values.FindIndex(value => value >= first - reach), highest = values.FindLastIndex(value => value <= third + reach);
        bool reaches = lowest >= 0 && highest >= lowest;
        double low = reaches ? Math.Min(first, values[lowest]) : first, high = reaches ? Math.Max(third, values[highest]) : third;
        return new OfficeChartBox(low, first, Quartile(0.5D), third, high, values.Sum(value => value / values.Count),
            values.Select((value, place) => (Place: place, Value: value)).Where(point => point.Value < low || point.Value > high ? settings.Outliers
                : settings.Points && point.Place > lowest && point.Place < highest).ToList(), settings, lines) {
            Count = values.Count, LowPlace = Math.Max(0, lowest), HighPlace = Math.Max(0, highest), FirstLabel = firstLabel
        };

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
        foreach ((_, double point) in box.Points)
            AddStyledPointShape(drawing, OfficeShape.Ellipse(BoxPointSize, BoxPointSize), center - BoxPointSize / 2D, toY(point) - BoxPointSize / 2D, color, style, null, 0D);
        double mean = toY(box.Mean), half = BoxMeanSize / 2D;
        if (box.Settings.MeanMarker) {
            AddBoxLine(drawing, center - half, mean - half, center + half, mean + half, color, box.Lines);
            AddBoxLine(drawing, center - half, mean + half, center + half, mean - half, color, box.Lines);
        }
        rectangle = new OfficeChartPointPlacement(left, top, width, Math.Max(0.01D, bottom - top), string.Empty, string.Empty, null, box.Median);
        return new OfficePoint(center, mean);
    }

    /// <summary>Labels every number of a box at its end of the line, mark or point: at the right unless another side is stored.</summary>
    private static void AddBoxLabels(OfficeDrawing drawing, OfficeChartSnapshot snapshot, OfficeChartLayout layout, OfficeChartStyle style, string category, OfficeSeries series,
        OfficeColor color, OfficeChartBox box, double center, double width, Func<double, double> toY, ChartPlotBounds plot, int seriesIndex, int categoryIndex) {
        if (!layout.ShowDataLabels) return;
        category = FormatOfficeLabelCategory(layout, category, series, categoryIndex);
        // A label that made room for another one would seem to belong to another line of the box.
        layout = layout with { PreventLabelOverlap = false };
        Add(box.LowPlace, box.Low, width * BoxCapShare / 2D, 0D);
        Add(box.HighPlace, box.High, width * BoxCapShare / 2D, 0D);
        Add(box.Count, box.FirstQuartile, width / 2D, 0D);
        Add(box.Count + 1, box.Median, width / 2D, 0D);
        Add(box.Count + 2, box.ThirdQuartile, width / 2D, 0D);
        if (box.Settings.MeanMarker) Add(box.Count + 3, box.Mean, BoxMeanSize / 2D, BoxMeanSize / 2D);
        foreach ((int place, double point) in box.Points) Add(place, point, BoxPointSize / 2D, BoxPointSize / 2D);

        void Add(int place, double value, double halfWidth, double halfHeight) {
            double y = toY(value);
            if (y < plot.Top - 0.01D || y > plot.Top + plot.Height + 0.01D ||
                CreateOfficeLabel(drawing, snapshot, layout, style, series, seriesIndex, categoryIndex, category, color, OfficeChartType.ColumnClustered, value: value,
                    labelIndex: box.FirstLabel + place) is not { } label) return;
            // The text itself touches what it labels.
            double beside = halfWidth - OfficeLabelSideInset, above = halfHeight - OfficeLabelTopInset;
            (double left, double top) = label.Layout.DataLabelPosition switch {
                OfficeChartDataLabelPosition.Left => (center - beside - label.Width, y - label.Height / 2D),
                OfficeChartDataLabelPosition.Top => (center - label.Width / 2D, y - above - label.Height),
                OfficeChartDataLabelPosition.Bottom => (center - label.Width / 2D, y + above),
                OfficeChartDataLabelPosition.Center => (center - label.Width / 2D, y - label.Height / 2D),
                _ => (center + beside, y - label.Height / 2D)
            };
            PlaceOfficeLabel(drawing, label, left, top, new OfficePoint(center, y));
        }
    }

    private static void AddBoxLine(OfficeDrawing drawing, double x1, double y1, double x2, double y2, OfficeColor color, OfficeChartPointStyle? style) {
        if (style?.ShowOutline == false) return;
        double left = Math.Min(x1, x2), top = Math.Min(y1, y2);
        AddShape(drawing, OfficeShape.Line(x1 - left, y1 - top, x2 - left, y2 - top), left, top, null, style?.OutlineColor ?? color,
            style?.OutlineWidth?.ToPoints() ?? 0.75D, OfficeStrokeDashStyle.Solid);
    }
}
