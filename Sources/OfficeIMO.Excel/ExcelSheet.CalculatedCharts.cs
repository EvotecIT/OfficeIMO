using System.Globalization;

namespace OfficeIMO.Excel {
    // Chart kinds calculated from one series and written as classic charts.
    public partial class ExcelSheet {
        private static bool IsCalculatedChartType(OfficeChartType type) =>
            type is OfficeChartType.Histogram or OfficeChartType.Pareto or OfficeChartType.Funnel or OfficeChartType.Waterfall;

        private static T SingleCalculatedSeries<T>(OfficeChartType type, IReadOnlyList<T> series, Func<T, OfficeChartType?> seriesType) {
            if (series.Count != 1)
                throw new ArgumentException($"A {type.ToString().ToLowerInvariant()} chart is calculated from exactly one series.", nameof(series));
            if (seriesType(series[0]) is { } own && own != type)
                throw new NotSupportedException($"{type} charts cannot be mixed with other chart types, but the series asks for {own}.");
            return series[0];
        }

        private ExcelChart AddCalculatedChart(OfficeChartType type, IReadOnlyList<string> categories, IReadOnlyList<double> values,
            string? seriesColorArgb, OfficeChartOptions? options, bool showInLegend = true) {
            ExcelChartOptions native = options as ExcelChartOptions ?? new ExcelChartOptions();
            OfficeLength width = options?.Width ?? OfficeLength.Pixels(
                type is OfficeChartType.Pareto or OfficeChartType.Waterfall ? 720 : 640);
            OfficeLength height = options?.Height ?? OfficeLength.Pixels(360);
            string title = options?.Title ?? type.ToString();
            return PlaceChart(() => type switch {
                OfficeChartType.Histogram => AddHistogramChart(values, native, title, width, height, seriesColorArgb ?? "4F46E5"),
                OfficeChartType.Pareto => AddParetoChart(categories, values, native, title, width, height, seriesColorArgb ?? "4F46E5", showInLegend),
                OfficeChartType.Funnel => AddFunnelChart(categories, values, native, title, width, height, seriesColorArgb ?? "0EA5E9", showInLegend),
                _ => AddWaterfallChart(categories, values, native, title, width, height, showInLegend)
            }, options);
        }

        private ExcelChart AddHistogramChart(IReadOnlyList<double> values, ExcelChartOptions options, string title,
            OfficeLength width, OfficeLength height, string seriesColorArgb) {
            int? binCount = options.Histogram.BinCount;
            double? binWidth = options.Histogram.BinWidth;
            List<double> observations = MaterializeFiniteChartValues(values, nameof(values), allowNegative: true);
            if (binCount.HasValue && binWidth.HasValue) {
                throw new ArgumentException("Set either Histogram.BinCount or Histogram.BinWidth, not both.", nameof(options));
            }
            if (binCount.HasValue && binCount.Value <= 0) {
                throw new ArgumentOutOfRangeException(nameof(options), "Histogram.BinCount must be positive.");
            }
            if (binWidth.HasValue && (!(binWidth.Value > 0) || double.IsInfinity(binWidth.Value))) {
                throw new ArgumentOutOfRangeException(nameof(options), "Histogram.BinWidth must be a positive finite number.");
            }

            double minimum = observations.Min();
            double maximum = observations.Max();
            double range = maximum - minimum;
            if (double.IsNaN(range) || double.IsInfinity(range)) {
                throw new ArgumentException("Histogram values span a range that is too large to aggregate safely.", nameof(values));
            }

            int effectiveBinCount;
            double effectiveBinWidth;
            if (minimum == maximum) {
                effectiveBinCount = 1;
                effectiveBinWidth = 1D;
            } else if (binWidth.HasValue) {
                effectiveBinWidth = binWidth.Value;
                double binCountQuotient = SnapHistogramBinCountQuotient(range / effectiveBinWidth);
                double requestedBinCount = Math.Max(1D, Math.Ceiling(binCountQuotient));
                if (double.IsNaN(requestedBinCount) || double.IsInfinity(requestedBinCount) || requestedBinCount > 10000D) {
                    throw new ArgumentOutOfRangeException(nameof(options), "A histogram cannot exceed 10,000 bins.");
                }

                effectiveBinCount = (int)requestedBinCount;
            } else {
                effectiveBinCount = binCount ?? Math.Max(1, (int)Math.Ceiling(Math.Sqrt(observations.Count)));
                effectiveBinWidth = range / effectiveBinCount;
            }
            if (effectiveBinCount > 10000) {
                throw new ArgumentOutOfRangeException(nameof(options), "A histogram cannot exceed 10,000 bins.");
            }
            if (!(effectiveBinWidth > 0) || double.IsInfinity(effectiveBinWidth)) {
                throw new ArgumentException("Histogram values and bin settings produce an unrepresentable bin width.", nameof(values));
            }

            var boundaries = new double[effectiveBinCount + 1];
            boundaries[0] = minimum;
            for (int index = 1; index <= effectiveBinCount; index++) {
                double boundary = index == effectiveBinCount
                    ? maximum
                    : minimum + (index * effectiveBinWidth);
                if (double.IsInfinity(boundary)
                    || minimum != maximum && !(boundary > boundaries[index - 1])) {
                    throw new ArgumentException("Histogram values and bin settings produce an unrepresentable bin boundary.", nameof(values));
                }

                boundaries[index] = boundary;
            }

            var counts = new double[effectiveBinCount];
            foreach (double observation in observations) {
                int index = minimum == maximum || observation == maximum
                    ? effectiveBinCount - 1
                    : (int)Math.Floor((observation - minimum) / effectiveBinWidth);
                counts[Math.Max(0, Math.Min(effectiveBinCount - 1, index))]++;
            }

            var categories = new string[effectiveBinCount];
            for (int index = 0; index < effectiveBinCount; index++) {
                categories[index] = FormatChartRange(boundaries[index], boundaries[index + 1]);
            }

            var data = new ExcelChartData(categories, new[] { new ExcelChartSeries("Frequency", counts, seriesColorArgb: seriesColorArgb) });
            ExcelChart chart = AddChart(data, options.Row, options.Column, width, height, OfficeChartType.ColumnClustered, title);
            chart.ApplyAuthoredSeriesStyles(data.Series);
            return chart.HideLegend()
                .SetCategoryAxisTitle("Bin")
                .SetValueAxisTitle("Frequency")
                .SetValueAxisNumberFormat("0", sourceLinked: false)
                .SetValueAxisGridlines(showMajor: true, showMinor: false, lineColor: OfficeColor.Parse("E5E7EB"), lineWidth: OfficeLength.Points(0.5));
        }

        private static double SnapHistogramBinCountQuotient(double quotient) {
            if (double.IsNaN(quotient) || double.IsInfinity(quotient)) {
                return quotient;
            }

            double nearestInteger = Math.Round(quotient);
            const double MachineEpsilon = 2.2204460492503131E-16;
            double tolerance = Math.Max(1D, Math.Abs(quotient)) * MachineEpsilon * 8D;
            return Math.Abs(quotient - nearestInteger) <= tolerance
                ? nearestInteger
                : quotient;
        }

        private ExcelChart AddParetoChart(IReadOnlyList<string> categories, IReadOnlyList<double> values, ExcelChartOptions options, string title,
            OfficeLength width, OfficeLength height, string seriesColorArgb, bool showInLegend) {
            List<(string Category, double Value)> points = MaterializeCategoryChartValues(categories, values, nameof(values), allowNegative: false)
                .OrderByDescending(point => point.Value)
                .ThenBy(point => point.Category, StringComparer.OrdinalIgnoreCase)
                .ToList();
            double total = points.Sum(point => point.Value);
            if (!(total > 0) || double.IsInfinity(total)) {
                throw new ArgumentException("Pareto values must contain a finite positive total.", nameof(values));
            }

            double running = 0;
            var cumulative = new double[points.Count];
            for (int index = 0; index < points.Count; index++) {
                running += points[index].Value;
                if (double.IsNaN(running) || double.IsInfinity(running)) {
                    throw new ArgumentException("Pareto values are too large to aggregate safely.", nameof(values));
                }

                cumulative[index] = running / total;
            }

            var data = new ExcelChartData(
                points.Select(point => point.Category),
                new[] {
                    new ExcelChartSeries("Value", points.Select(point => point.Value), OfficeChartType.ColumnClustered, OfficeChartAxisGroup.Primary, seriesColorArgb),
                    new ExcelChartSeries("Cumulative %", cumulative, OfficeChartType.Line, OfficeChartAxisGroup.Secondary, "F59E0B")
                });
            ExcelChart chart = AddChart(data, options.Row, options.Column, width, height, OfficeChartType.ColumnClustered, title);
            chart.Legend(OfficeChartLegendPosition.Bottom);
            chart.ApplyAuthoredSeriesStyles(data.Series, new[] { showInLegend, showInLegend });
            return chart
                .SetSeriesLineColor(1, OfficeColor.Parse("F59E0B"), OfficeLength.Points(2))
                .SetSeriesMarker(1, OfficeChartMarkerShape.Circle, size: OfficeLength.Points(6), fillColor: OfficeColor.Parse("F59E0B"), lineColor: OfficeColor.Parse("F59E0B"))
                .SetValueAxisNumberFormat("0%", sourceLinked: false, OfficeChartAxisGroup.Secondary)
                .SetValueAxisScale(minimum: 0, maximum: 1, majorUnit: 0.2, axisGroup: OfficeChartAxisGroup.Secondary)
                .SetValueAxisGridlines(showMajor: true, showMinor: false, lineColor: OfficeColor.Parse("E5E7EB"), lineWidth: OfficeLength.Points(0.5));
        }

        private ExcelChart AddFunnelChart(IReadOnlyList<string> categories, IReadOnlyList<double> values, ExcelChartOptions options, string title,
            OfficeLength width, OfficeLength height, string seriesColorArgb, bool showInLegend) {
            IEnumerable<(string Category, double Value)> source = MaterializeCategoryChartValues(categories, values, nameof(values), allowNegative: false);
            List<(string Category, double Value)> points = (options.Funnel.SortDescending
                ? source.OrderByDescending(point => point.Value).ThenBy(point => point.Category, StringComparer.OrdinalIgnoreCase)
                : source).ToList();
            double maximum = points.Max(point => point.Value);
            if (!(maximum > 0)) {
                throw new ArgumentException("Funnel values must contain a positive value.", nameof(values));
            }

            double[] spacer = points.Select(point => (maximum - point.Value) / 2D).ToArray();
            double[] actual = points.Select(point => point.Value).ToArray();
            var data = new ExcelChartData(
                points.Select(point => point.Category),
                new[] {
                    new ExcelChartSeries("Left spacer", spacer),
                    new ExcelChartSeries("Value", actual, seriesColorArgb: seriesColorArgb),
                    new ExcelChartSeries("Right spacer", spacer)
                });
            ExcelChart chart = AddChart(data, options.Row, options.Column, width, height, OfficeChartType.BarStacked, title);
            chart.ApplyAuthoredSeriesStyles(data.Series, new[] { false, showInLegend, false });
            return chart.SetSeriesNoFill(0)
                .SetSeriesNoFill(2)
                .SetSeriesDataLabels(1, ExcelChart.ExplicitLabels(position: OfficeChartDataLabelPosition.Center, numberFormat: GetValueFormat(actual)))
                .SetCategoryAxisReverseOrder()
                .SetValueAxisGridlines(showMajor: false, showMinor: false);
        }

        private ExcelChart AddWaterfallChart(IReadOnlyList<string> categories, IReadOnlyList<double> changes, ExcelChartOptions options, string title,
            OfficeLength width, OfficeLength height, bool showInLegend) {
            bool includeTotal = options.Waterfall.IncludeTotal;
            string totalLabel = options.Waterfall.TotalLabel;
            List<(string Category, double Value)> points = MaterializeCategoryChartValues(categories, changes, nameof(changes), allowNegative: true);
            int count = points.Count + (includeTotal ? 1 : 0);
            var chartCategories = new List<string>(count);
            var baseline = new double[count];
            var increases = new double[count];
            var decreases = new double[count];
            var totals = new double[count];
            double running = 0;
            for (int index = 0; index < points.Count; index++) {
                (string category, double change) = points[index];
                double next = running + change;
                if (double.IsNaN(next) || double.IsInfinity(next)) {
                    throw new ArgumentException("Waterfall changes are too large to aggregate safely.", nameof(changes));
                }

                double roundingTolerance = 3.552713678800501E-15D
                    * Math.Max(1D, Math.Abs(next));
                if (next < 0 && next >= -roundingTolerance) {
                    next = 0;
                }

                if (next < 0) {
                    throw new ArgumentException("The compatible waterfall recipe requires a non-negative running total.", nameof(changes));
                }

                chartCategories.Add(category);
                if (change >= 0) {
                    baseline[index] = running;
                    increases[index] = change;
                } else {
                    baseline[index] = next;
                    decreases[index] = -change;
                }
                running = next;
            }

            if (includeTotal) {
                chartCategories.Add(string.IsNullOrWhiteSpace(totalLabel) ? "Total" : totalLabel.Trim());
                totals[count - 1] = running;
            }

            var series = new List<ExcelChartSeries> {
                new ExcelChartSeries("Baseline", baseline),
                new ExcelChartSeries("Increase", increases, seriesColorArgb: "16A34A"),
                new ExcelChartSeries("Decrease", decreases, seriesColorArgb: "DC2626")
            };
            var visibleSeriesStyles = new List<bool> { false, showInLegend, showInLegend };
            if (includeTotal) {
                series.Add(new ExcelChartSeries("Total", totals, seriesColorArgb: "2563EB"));
                visibleSeriesStyles.Add(showInLegend);
            }

            var data = new ExcelChartData(chartCategories, series);
            ExcelChart chart = AddChart(data, options.Row, options.Column, width, height, OfficeChartType.ColumnStacked, title);
            double[] changed = points.Select(point => point.Value).ToArray();
            chart.ApplyAuthoredSeriesStyles(data.Series, visibleSeriesStyles);
            chart.SetSeriesNoFill(0)
                .SetValueAxisGridlines(showMajor: true, showMinor: false, lineColor: OfficeColor.Parse("E5E7EB"), lineWidth: OfficeLength.Points(0.5))
                .SetValueAxisNumberFormat(GetAxisFormat(baseline.Zip(increases, (lower, change) => lower + change).Max()), sourceLinked: false);

            var increasePoints = new List<int>();
            var decreasePoints = new List<int>();
            for (int index = 0; index < points.Count; index++) {
                if (points[index].Value > 0) {
                    increasePoints.Add(index);
                } else if (points[index].Value < 0) {
                    decreasePoints.Add(index);
                }
            }

            if (increasePoints.Count > 0) {
                chart.SetSeriesDataLabelsForPoints(1, increasePoints, showValue: true,
                    position: OfficeChartDataLabelPosition.OutsideEnd, numberFormat: GetValueFormat(changed, "+"));
            }
            if (decreasePoints.Count > 0) {
                chart.SetSeriesDataLabelsForPoints(2, decreasePoints, showValue: true,
                    position: OfficeChartDataLabelPosition.OutsideEnd, numberFormat: GetValueFormat(changed, "-"));
            }

            if (includeTotal) {
                chart.SetSeriesDataLabelsForPoints(3, new[] { count - 1 }, showValue: true,
                    position: OfficeChartDataLabelPosition.OutsideEnd, numberFormat: GetValueFormat(changed));
            }

            return chart;
        }

        // A format with optional decimals leaves a separator behind whole numbers, so the decimals are counted: up to four, or
        // enough for three digits of the smallest value. Smaller values than a cell shows in twelve decimals get an exponent.
        private static string GetValueFormat(IReadOnlyList<double> values, string sign = "") {
            const double tiny = 1E-10D;
            double[] sizes = values.Select(value => Math.Abs(value)).Where(value => value > 0D).ToArray(), usual = sizes.Where(value => value >= tiny).ToArray();
            int limit = Math.Max(4, 2 + (int)Math.Ceiling(-Math.Log10(usual.DefaultIfEmpty(1D).Min()))), decimals = 0;
            // Sums such as 0.30000000000000004 differ from what they stand for by less than the digits that Excel shows.
            while (decimals < limit && usual.Any(value => Math.Abs(value - Math.Round(value, decimals)) > value * 1E-13D)) decimals++;
            string format = sign + (decimals == 0 ? "#,##0" : "#,##0." + new string('0', decimals));
            return usual.Length == sizes.Length ? format : "[=0]0;[<0.0000000001]" + sign + "0.00E+00;" + format;
        }

        // The steps of an axis can have decimals when the values have none, but only where no thousands need a separator.
        private static string GetAxisFormat(double maximum) => maximum >= 100D ? "#,##0" : "General";

        private static List<double> MaterializeFiniteChartValues(IEnumerable<double> values, string parameterName, bool allowNegative) {
            ArgumentNullException.ThrowIfNull(values, parameterName);

            List<double> materialized = values.ToList();
            if (materialized.Count == 0) {
                throw new ArgumentException("At least one value is required.", parameterName);
            }

            if (materialized.Any(value => double.IsNaN(value) || double.IsInfinity(value) || (!allowNegative && value < 0))) {
                throw new ArgumentException(allowNegative
                    ? "Chart values must be finite numbers."
                    : "Chart values must be finite non-negative numbers.", parameterName);
            }

            return materialized;
        }

        private static List<(string Category, double Value)> MaterializeCategoryChartValues(
            IEnumerable<string> categories,
            IEnumerable<double> values,
            string parameterName,
            bool allowNegative) {
            ArgumentNullException.ThrowIfNull(categories);

            List<string> materializedCategories = categories.Select(category => category ?? string.Empty).ToList();
            List<double> materializedValues = MaterializeFiniteChartValues(values, parameterName, allowNegative);
            if (materializedCategories.Count != materializedValues.Count) {
                throw new ArgumentException("Categories and values must contain the same number of items.", parameterName);
            }

            return materializedCategories
                .Select((category, index) => (category, materializedValues[index]))
                .ToList();
        }

        private static string FormatChartRange(double lower, double upper) {
            string lowerText = lower.ToString("G15", CultureInfo.InvariantCulture);
            string upperText = upper.ToString("G15", CultureInfo.InvariantCulture);
            if (lower != upper && string.Equals(lowerText, upperText, StringComparison.Ordinal)) {
                lowerText = OfficeIMO.Core.Internal.OfficeRoundTripText.Format(lower, CultureInfo.InvariantCulture);
                upperText = OfficeIMO.Core.Internal.OfficeRoundTripText.Format(upper, CultureInfo.InvariantCulture);
            }

            return lowerText + " – " + upperText;
        }
    }
}
