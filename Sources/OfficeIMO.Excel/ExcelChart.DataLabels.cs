#pragma warning disable RS0026, RS0027 // The series is chosen by plot-order index or by name; only the name overloads take ignoreCase.
using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.Excel.OpenXml.ExcelChartXml;

namespace OfficeIMO.Excel {
    // Represents a chart on a worksheet.
    public sealed partial class ExcelChart {
        /// <summary>
        /// Applies data label settings to every chart group. Template members left null keep the current setting.
        /// </summary>
        /// <param name="template">The label content, position, number format, separator, text, shape and leader-line settings.</param>
        [PowerForge.Fluent.FluentMutator]
        internal ExcelChart SetDataLabels(OfficeChartDataLabelTemplate template) {
            ArgumentNullException.ThrowIfNull(template);
            ValidateDataLabelTemplate(template, singlePoint: false);
            if (!ForEachDataLabelChartGroup(chartGroup => ApplyDataLabelTemplate(EnsureDataLabels(chartGroup), template))) {
                return this;
            }

            Save();
            return this;
        }

        /// <summary>
        /// Applies data label settings to one series. Template members left null keep the current setting.
        /// </summary>
        /// <param name="seriesIndex">Zero-based series position in plot order.</param>
        /// <param name="template">The label settings.</param>
        public ExcelChart SetSeriesDataLabels(int seriesIndex, OfficeChartDataLabelTemplate template) {
            ArgumentOutOfRangeException.ThrowIfNegative(seriesIndex);
            ArgumentNullException.ThrowIfNull(template);
            ValidateDataLabelTemplate(template, singlePoint: false);
            if (!ApplySeriesByIndex(seriesIndex, series => ApplyDataLabelTemplate(EnsureDataLabels(series), template))) {
                throw new InvalidOperationException($"Series index {seriesIndex} was not found.");
            }

            Save();
            return this;
        }

        /// <summary>
        /// Applies data label settings to the series with this name. Template members left null keep the current setting.
        /// </summary>
        /// <param name="seriesName">The series name.</param>
        /// <param name="template">The label settings.</param>
        /// <param name="ignoreCase">Whether the name is matched without regard to case.</param>
        public ExcelChart SetSeriesDataLabels(string seriesName, OfficeChartDataLabelTemplate template, bool ignoreCase = true) {
            ArgumentNullException.ThrowIfNull(seriesName);
            ArgumentNullException.ThrowIfNull(template);
            ValidateDataLabelTemplate(template, singlePoint: false);
            if (!ApplySeriesByName(seriesName, ignoreCase, series => ApplyDataLabelTemplate(EnsureDataLabels(series), template))) {
                throw new InvalidOperationException($"Series '{seriesName}' was not found.");
            }

            Save();
            return this;
        }

        /// <summary>
        /// Applies data label settings to one point of a series. Leader lines belong to the whole series, so a template
        /// for one point cannot set them.
        /// </summary>
        /// <param name="seriesIndex">Zero-based series position in plot order.</param>
        /// <param name="pointIndex">Zero-based point index in the series.</param>
        /// <param name="template">The label settings.</param>
        public ExcelChart SetSeriesDataLabels(int seriesIndex, int pointIndex, OfficeChartDataLabelTemplate template) {
            ArgumentOutOfRangeException.ThrowIfNegative(seriesIndex);
            ArgumentOutOfRangeException.ThrowIfNegative(pointIndex);
            ArgumentNullException.ThrowIfNull(template);
            ValidateDataLabelTemplate(template, singlePoint: true);
            if (!ApplySeriesByIndex(seriesIndex, series => ApplyDataLabelTemplate(EnsureDataLabel(series, pointIndex), template))) {
                throw new InvalidOperationException($"Series index {seriesIndex} was not found.");
            }

            Save();
            return this;
        }

        /// <summary>
        /// Applies data label settings to one point of the series with this name. Leader lines belong to the whole series,
        /// so a template for one point cannot set them.
        /// </summary>
        /// <param name="seriesName">The series name.</param>
        /// <param name="pointIndex">Zero-based point index in the series.</param>
        /// <param name="template">The label settings.</param>
        /// <param name="ignoreCase">Whether the name is matched without regard to case.</param>
        public ExcelChart SetSeriesDataLabels(string seriesName, int pointIndex, OfficeChartDataLabelTemplate template, bool ignoreCase = true) {
            ArgumentNullException.ThrowIfNull(seriesName);
            ArgumentOutOfRangeException.ThrowIfNegative(pointIndex);
            ArgumentNullException.ThrowIfNull(template);
            ValidateDataLabelTemplate(template, singlePoint: true);
            if (!ApplySeriesByName(seriesName, ignoreCase, series => ApplyDataLabelTemplate(EnsureDataLabel(series, pointIndex), template))) {
                throw new InvalidOperationException($"Series '{seriesName}' was not found.");
            }

            Save();
            return this;
        }

        internal ExcelChart SetSeriesDataLabelsForPoints(int seriesIndex, IReadOnlyList<int> pointIndices,
            bool? showValue = null, bool? showCategoryName = null, bool? showSeriesName = null,
            bool? showLegendKey = null, bool? showPercent = null, bool? showBubbleSize = null,
            OfficeChartDataLabelPosition? position = null, string? numberFormat = null, bool sourceLinked = false) {
            ArgumentOutOfRangeException.ThrowIfNegative(seriesIndex);
            ArgumentNullException.ThrowIfNull(pointIndices);
            if (numberFormat != null && string.IsNullOrWhiteSpace(numberFormat)) {
                throw new ArgumentException("Number format cannot be empty.", nameof(numberFormat));
            }

            bool applied = ApplySeriesByIndex(seriesIndex, series => {
                OfficeXmlNode labels = EnsureDataLabels(series);
                var labelsByIndex = new Dictionary<uint, OfficeXmlNode>();
                foreach (OfficeXmlNode existing in labels.Children(C, "dLbl")) {
                    uint? existingIndex = existing.Child(C, "idx").UInt32Val();
                    if (existingIndex.HasValue && !labelsByIndex.ContainsKey(existingIndex.Value)) {
                        labelsByIndex.Add(existingIndex.Value, existing);
                    }
                }

                var requested = new HashSet<uint>();
                foreach (int pointIndex in pointIndices) {
                    if (pointIndex < 0) {
                        throw new ArgumentOutOfRangeException(nameof(pointIndices), "Point indices cannot be negative.");
                    }

                    uint index = (uint)pointIndex;
                    if (!requested.Add(index)) continue;
                    if (!labelsByIndex.TryGetValue(index, out OfficeXmlNode label)) {
                        label = InsertDataLabel(labels, index);
                        labelsByIndex.Add(index, label);
                    }

                    ApplyDataLabelOverrides(label, showLegendKey, showValue, showCategoryName, showSeriesName,
                        showPercent, showBubbleSize, position, numberFormat, numberFormat != null ? sourceLinked : (bool?)null);
                }
            });

            if (!applied) {
                throw new InvalidOperationException($"Series index {seriesIndex} was not found.");
            }

            Save();
            return this;
        }

        // Data labels are set on these chart groups, in this order.
        private static readonly string[] DataLabelChartGroupNames = {
            "barChart", "bar3DChart", "lineChart", "line3DChart", "areaChart", "area3DChart", "pieChart", "pie3DChart",
            "ofPieChart", "doughnutChart", "scatterChart", "bubbleChart", "radarChart", "stockChart"
        };

        // Runs apply on every chart group that takes data labels; false when the chart has no plot area.
        private bool ForEachDataLabelChartGroup(Action<OfficeXmlNode> apply) {
            OfficeXmlNode plotArea = ChartNode().Child(C, "plotArea");
            if (plotArea.IsNone) {
                return false;
            }

            foreach (string chartGroupName in DataLabelChartGroupNames) {
                foreach (OfficeXmlNode chartGroup in plotArea.Children(C, chartGroupName)) {
                    apply(chartGroup);
                }
            }
            return true;
        }
    }
}
