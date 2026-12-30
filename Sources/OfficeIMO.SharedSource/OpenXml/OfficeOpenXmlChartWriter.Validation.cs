using OfficeIMO.Drawing;

namespace OfficeIMO.OpenXml.Internal {
    internal static partial class OfficeOpenXmlChartWriter {
        /// <param name="data">The chart data to validate.</param>
        /// <param name="defaultKind">The chart's default family.</param>
        /// <param name="allowEmptyValues">Whether NaN series values (empty cells read from a native cache) are accepted.</param>
        /// <param name="maximumTotalPoints">Points of all series together. A reader may accept more than a new chart can have.</param>
        /// <param name="allowSecondaryBars">Whether horizontal bars may be on both axes, which a chart read from a file can have.</param>
        internal static void ValidateSharedChartData(OfficeChartData data, OfficeChartType defaultKind, bool allowEmptyValues = false,
            long maximumTotalPoints = MaximumSharedChartPoints, bool allowSecondaryBars = false) {
            ArgumentNullException.ThrowIfNull(data);
            if (!Enum.IsDefined(typeof(OfficeChartType), defaultKind))
                throw new ArgumentOutOfRangeException(nameof(defaultKind), "Chart kind is not supported.");
            if (data.Series.Any(series => series.ChartType.HasValue && !Enum.IsDefined(typeof(OfficeChartType), series.ChartType.Value) ||
                !Enum.IsDefined(typeof(OfficeChartAxisGroup), series.AxisGroup)))
                throw new ArgumentException("Series chart kinds and axis groups must be supported values.", nameof(data));
            ValidateSharedWorkbookDimensionsAndValues(data, defaultKind, allowEmptyValues, maximumTotalPoints);
            if (defaultKind == OfficeChartType.Scatter && data.Series.Count > SpreadsheetMaximumColumns / 2)
                throw new ArgumentException("Scatter chart data exceeds the embedded worksheet column limit.", nameof(data));
            if (defaultKind == OfficeChartType.Bubble) {
                int maximumPoints = data.Series
                    .Select(series => series.Values.Count)
                    .DefaultIfEmpty(0)
                    .Max();
                long totalPoints = data.Series.Sum(series =>
                    (long)series.Values.Count);
                ValidateBubbleWorkbookDimensions(
                    data.Series.Count, maximumPoints, totalPoints, maximumTotalPoints);
            }
            for (int index = 0; index < data.Series.Count; index++) {
                OfficeSeries series = data.Series[index];
                OfficeOpenXmlChartTrendlines.Validate(series.Trendline, nameof(data));
                if (series.Values.Count == 0) {
                    throw new ArgumentException("Chart series cannot be empty.", nameof(data));
                }
                if (defaultKind == OfficeChartType.Scatter || defaultKind == OfficeChartType.Bubble) {
                    if (series.XValues != null && series.XValues.Count != series.Values.Count) {
                        throw new ArgumentException("Numeric X and Y value counts must match.", nameof(data));
                    }
                    if (defaultKind == OfficeChartType.Bubble &&
                        (series.BubbleSizes == null || series.BubbleSizes.Count != series.Values.Count)) {
                        throw new ArgumentException(
                            "Every bubble series must provide one bubble size for each X/Y point.", nameof(data));
                    }
                } else if (series.Values.Count != data.Categories.Count) {
                    throw new ArgumentException("Every chart series must match the category count.", nameof(data));
                }
            }

            if (data.Series.Any(series => Is3DKind(series.ChartType ?? defaultKind)) &&
                (data.Series.Select(series => series.ChartType ?? defaultKind).Distinct().Count() > 1 ||
                 data.Series.Any(series => series.AxisGroup == OfficeChartAxisGroup.Secondary)))
                throw new NotSupportedException("3-D charts cannot be combined with other chart families or secondary axes.");
            List<SharedSeriesDescriptor> descriptors = DescribeSharedSeries(data, defaultKind);
            if (descriptors.Any(item => item.Kind is OfficeChartType.PieOfPie or OfficeChartType.BarOfPie) &&
                (descriptors.Count != 1 || descriptors[0].AxisGroup != OfficeChartAxisGroup.Primary))
                throw new NotSupportedException("A split pie requires one primary-axis series.");
            if (descriptors.Any(item => item.Series.PointExplosions != null &&
                    item.Kind is not OfficeChartType.Pie and not OfficeChartType.Doughnut))
                throw new NotSupportedException("Point explosions require a pie or doughnut chart.");
            if (descriptors.Count(item => item.Kind == OfficeChartType.Pie) > 1)
                throw new NotSupportedException("A pie chart supports one series; use a doughnut chart for multiple rings.");
            bool hasSecondary = descriptors.Any(item => item.AxisGroup == OfficeChartAxisGroup.Secondary);
            if (hasSecondary && descriptors.All(item => item.AxisGroup == OfficeChartAxisGroup.Secondary)) {
                throw new NotSupportedException("A secondary-axis chart requires at least one primary-axis series.");
            }

            if (descriptors.Any(item => item.Kind == OfficeChartType.Stock || IsSurfaceKind(item.Kind))) {
                if (descriptors.Select(item => item.Kind).Distinct().Count() > 1 || hasSecondary)
                    throw new NotSupportedException("Stock and surface charts cannot be combined with other chart families or secondary axes.");
                if (descriptors[0].Kind == OfficeChartType.Stock && descriptors.Count is < 3 or > 4)
                    throw new ArgumentException(
                        "A stock chart needs three series (high, low, close) or four (open, high, low, close).", nameof(data));
                return;
            }

            if (defaultKind == OfficeChartType.Scatter || defaultKind == OfficeChartType.Bubble ||
                descriptors.Any(item => item.Kind == OfficeChartType.Scatter ||
                                        item.Kind == OfficeChartType.Bubble)) {
                bool sameNumericKind = descriptors.All(item => item.Kind == defaultKind);
                if ((defaultKind != OfficeChartType.Scatter && defaultKind != OfficeChartType.Bubble) ||
                    !sameNumericKind || hasSecondary) {
                    throw new NotSupportedException(
                        "Scatter and bubble series cannot be combined with other chart families or secondary axes.");
                }
                foreach (OfficeSeries series in data.Series) {
                    if (series.XValues == null) ParseScatterCategories(data.Categories);
                }
                return;
            }

            bool hasHorizontalBar = descriptors.Any(item => IsHorizontalBarKind(item.Kind));
            if (hasHorizontalBar && (descriptors.Any(item => !IsHorizontalBarKind(item.Kind)) || hasSecondary && !allowSecondaryBars)) {
                throw new NotSupportedException("Horizontal bar charts cannot be mixed with other families or secondary axes.");
            }

            bool hasStandalone = descriptors.Any(item => item.Kind == OfficeChartType.Pie ||
                item.Kind == OfficeChartType.Doughnut || item.Kind == OfficeChartType.Radar);
            if (hasStandalone && (descriptors.Select(item => item.Kind).Distinct().Count() > 1 || hasSecondary)) {
                throw new NotSupportedException("Pie, doughnut, and radar charts cannot participate in combo or secondary-axis charts.");
            }
        }

        private static void ValidateSharedWorkbookDimensionsAndValues(
            OfficeChartData data, OfficeChartType defaultKind, bool allowEmptyValues, long maximumTotalPoints) {
            const int maximumCellTextLength = 32767;
            long totalPoints = data.Series.Sum(series =>
                (long)series.Values.Count);
            ValidateSharedWorkbookDimensions(data.Categories.Count,
                data.Series.Count, totalPoints, maximumTotalPoints);
            if (data.Categories.Any(category => category != null && category.Length > maximumCellTextLength)) {
                throw new ArgumentException("Chart category text exceeds the embedded worksheet cell limit.", nameof(data));
            }
            foreach (OfficeSeries series in data.Series) {
                int generatedHeaderLength = defaultKind == OfficeChartType.Bubble ? 5 :
                    defaultKind == OfficeChartType.Scatter ? 2 : 0;
                if (series.Name.Length > maximumCellTextLength - generatedHeaderLength) {
                    throw new ArgumentException("Chart series text exceeds the embedded worksheet cell limit, including generated headers.", nameof(data));
                }
                if (series.Values.Any(value => double.IsNaN(value) && !allowEmptyValues
                        || double.IsInfinity(value))
                    || series.XValues?.Any(value => double.IsNaN(value) && !allowEmptyValues
                        || double.IsInfinity(value)) == true
                    || series.BubbleSizes?.Any(value => double.IsNaN(value)
                        || double.IsInfinity(value)) == true) {
                    throw new ArgumentOutOfRangeException(nameof(data),
                        "Chart data must contain only finite numeric values.");
                }
                if (!allowEmptyValues && series.BubbleSizes?.Any(value => value < 0D) == true) {
                    throw new ArgumentOutOfRangeException(nameof(data),
                        "Bubble sizes must not be negative in Word and PowerPoint charts.");
                }
            }
        }

        internal static void ValidateSharedWorkbookDimensions(
            int categoryCount, int seriesCount, long totalPoints, long maximumTotalPoints = MaximumSharedChartPoints) {
            if (categoryCount > SpreadsheetMaximumRows - 1) {
                throw new ArgumentException(
                    "Chart data exceeds the embedded worksheet row limit.",
                    "data");
            }
            if (seriesCount > SpreadsheetMaximumColumns - 1) {
                throw new ArgumentException(
                    "Chart data exceeds the embedded worksheet column limit.",
                    "data");
            }
            if (totalPoints > maximumTotalPoints) {
                throw new ArgumentException(
                    "Chart data exceeds the shared chart total point limit.",
                    "data");
            }
        }

        internal static void ValidateBubbleWorkbookDimensions(
            int seriesCount, int maximumPoints, long totalPoints, long maximumTotalPoints = MaximumSharedChartPoints) {
            if (seriesCount >
                SpreadsheetMaximumColumns / BubbleWorkbookColumnsPerSeries) {
                throw new ArgumentException(
                    "Bubble chart data exceeds the embedded worksheet column limit.",
                    "data");
            }
            if (maximumPoints > SpreadsheetMaximumRows - 1) {
                throw new ArgumentException(
                    "Bubble chart data exceeds the embedded worksheet row limit.",
                    "data");
            }
            if (maximumPoints > maximumTotalPoints) {
                throw new ArgumentException(
                    "Bubble chart data exceeds the shared chart snapshot point limit.",
                    "data");
            }
            if (totalPoints > maximumTotalPoints) {
                throw new ArgumentException(
                    "Bubble chart data exceeds the shared chart total point limit.",
                    "data");
            }
        }

    }
}
