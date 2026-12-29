using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.Excel.OpenXml.ExcelChartXml;

namespace OfficeIMO.Excel {
    // Represents a chart on a worksheet.
    public sealed partial class ExcelChart {
        /// <summary>
        /// Removes the fill from a chart series and optionally removes its outline.
        /// </summary>
        public ExcelChart SetSeriesNoFill(int seriesIndex, bool noLine = true) {
            ArgumentOutOfRangeException.ThrowIfNegative(seriesIndex);

            bool applied = ApplySeriesByIndex(seriesIndex, (OfficeXmlNode series) => {
                OfficeXmlNode props = EnsureChartShapeProperties(series);
                ApplyNoFill(props);
                if (noLine) {
                    ApplyNoLine(props);
                }
            });

            if (!applied) {
                throw new InvalidOperationException($"Series index {seriesIndex} was not found.");
            }

            Save();
            return this;
        }

        /// <summary>
        /// Sets the fill color for a chart series by index.
        /// </summary>
        public ExcelChart SetSeriesFillColor(int seriesIndex, OfficeColor color) {
            ArgumentOutOfRangeException.ThrowIfNegative(seriesIndex);

            bool applied = ApplySeriesByIndex(seriesIndex, (OfficeXmlNode series) => {
                OfficeXmlNode props = EnsureChartShapeProperties(series);
                ApplySolidFill(props, color);
                ClearAutomaticSeriesColor(series);
            });

            if (!applied) {
                throw new InvalidOperationException($"Series index {seriesIndex} was not found.");
            }

            Save();
            return this;
        }

        /// <summary>
        /// Sets the fill color for a chart series by name.
        /// </summary>
        public ExcelChart SetSeriesFillColor(string seriesName, OfficeColor color, bool ignoreCase = true) {
            ArgumentNullException.ThrowIfNull(seriesName);

            bool applied = ApplySeriesByName(seriesName, ignoreCase, (OfficeXmlNode series) => {
                OfficeXmlNode props = EnsureChartShapeProperties(series);
                ApplySolidFill(props, color);
                ClearAutomaticSeriesColor(series);
            });

            if (!applied) {
                throw new InvalidOperationException($"Series '{seriesName}' was not found.");
            }

            Save();
            return this;
        }

        /// <summary>
        /// Sets the line color for a chart series by index.
        /// </summary>
        public ExcelChart SetSeriesLineColor(int seriesIndex, OfficeColor color, OfficeLength? width = null) {
            OfficeChartStyleBounds.ValidateLineWidth(width?.ToPoints(), nameof(width), allowZero: true);
            ArgumentOutOfRangeException.ThrowIfNegative(seriesIndex);

            bool applied = ApplySeriesByIndex(seriesIndex, (OfficeXmlNode series) => {
                OfficeXmlNode props = EnsureChartShapeProperties(series);
                ApplyLine(props, color, width);
                ClearAutomaticSeriesColor(series);
            });

            if (!applied) {
                throw new InvalidOperationException($"Series index {seriesIndex} was not found.");
            }

            Save();
            return this;
        }

        /// <summary>
        /// Sets the line color for a chart series by name.
        /// </summary>
        public ExcelChart SetSeriesLineColor(string seriesName, OfficeColor color, OfficeLength? width = null, bool ignoreCase = true) {
            OfficeChartStyleBounds.ValidateLineWidth(width?.ToPoints(), nameof(width), allowZero: true);
            ArgumentNullException.ThrowIfNull(seriesName);

            bool applied = ApplySeriesByName(seriesName, ignoreCase, (OfficeXmlNode series) => {
                OfficeXmlNode props = EnsureChartShapeProperties(series);
                ApplyLine(props, color, width);
                ClearAutomaticSeriesColor(series);
            });

            if (!applied) {
                throw new InvalidOperationException($"Series '{seriesName}' was not found.");
            }

            Save();
            return this;
        }

#pragma warning disable RS0026 // The series is chosen by plot-order index or by name.
        /// <summary>
        /// Sets the marker style for a chart series by index.
        /// </summary>
        public ExcelChart SetSeriesMarker(int seriesIndex, OfficeChartMarkerShape? style = null, OfficeLength? size = null, OfficeColor? fillColor = null, OfficeColor? lineColor = null, OfficeLength? lineWidth = null) {
            ArgumentOutOfRangeException.ThrowIfNegative(seriesIndex);
            if (size.HasValue && (size.Value < OfficeLength.Points(2) || size.Value > OfficeLength.Points(72))) {
                throw new ArgumentOutOfRangeException(nameof(size), "Marker size must be between 2 and 72.");
            }

            OfficeChartStyleBounds.ValidateLineWidth(lineWidth?.ToPoints(), nameof(lineWidth), allowZero: true);
            bool applied = ApplySeriesMarkerByIndex(seriesIndex, (OfficeXmlNode marker) => {
                ApplyMarker(marker, style, size, fillColor, lineColor, lineWidth);
            });

            if (!applied) {
                throw new InvalidOperationException($"Series index {seriesIndex} was not found.");
            }

            Save();
            return this;
        }

        /// <summary>
        /// Sets the marker style for a chart series by name.
        /// </summary>
        public ExcelChart SetSeriesMarker(string seriesName, OfficeChartMarkerShape? style = null, OfficeLength? size = null, OfficeColor? fillColor = null, OfficeColor? lineColor = null, OfficeLength? lineWidth = null, bool ignoreCase = true) {
            ArgumentNullException.ThrowIfNull(seriesName);
            if (size.HasValue && (size.Value < OfficeLength.Points(2) || size.Value > OfficeLength.Points(72))) {
                throw new ArgumentOutOfRangeException(nameof(size), "Marker size must be between 2 and 72.");
            }

            OfficeChartStyleBounds.ValidateLineWidth(lineWidth?.ToPoints(), nameof(lineWidth), allowZero: true);
            bool applied = ApplySeriesMarkerByName(seriesName, ignoreCase, (OfficeXmlNode marker) => {
                ApplyMarker(marker, style, size, fillColor, lineColor, lineWidth);
            });

            if (!applied) {
                throw new InvalidOperationException($"Series '{seriesName}' was not found.");
            }

            Save();
            return this;
        }
#pragma warning restore RS0026

        /// <summary>
        /// Sets chart area fill/line styling.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal ExcelChart SetChartAreaStyle(OfficeColor? fillColor = null, OfficeColor? lineColor = null,
            OfficeLength? lineWidth = null, bool noFill = false, bool noLine = false) {
            ValidateAreaStyle(fillColor, lineColor, lineWidth, noFill, noLine);

            OfficeXmlNode chartSpace = ChartSpaceNode();
            if (chartSpace.IsNone) {
                return this;
            }

            OfficeXmlNode existing = chartSpace.Child(C, "spPr");
            OfficeXmlNode props = existing.Exists ? existing : chartSpace.AddOrdered(chartSpace.New(C, "spPr"), CChartSpaceView.Order);
            ApplyAreaStyle(props, fillColor, lineColor, lineWidth, noFill, noLine);

            Save();
            return this;
        }

        /// <summary>
        /// Sets plot area fill/line styling.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal ExcelChart SetPlotAreaStyle(OfficeColor? fillColor = null, OfficeColor? lineColor = null,
            OfficeLength? lineWidth = null, bool noFill = false, bool noLine = false) {
            ValidateAreaStyle(fillColor, lineColor, lineWidth, noFill, noLine);

            OfficeXmlNode plotArea = ChartNode().Child(C, "plotArea");
            if (plotArea.IsNone) {
                return this;
            }

            OfficeXmlNode existing = plotArea.Child(C, "spPr");
            OfficeXmlNode props = existing.Exists ? existing : plotArea.AddOrdered(plotArea.New(C, "spPr"), CPlotAreaView.Order);
            ApplyAreaStyle(props, fillColor, lineColor, lineWidth, noFill, noLine);

            Save();
            return this;
        }

        /// <summary>
        /// Adds, replaces or removes the trendline of a chart series.
        /// </summary>
        /// <param name="seriesIndex">Zero-based series position in plot order.</param>
        /// <param name="trendline">The trendline to draw, or null to remove the series' trendlines.</param>
        public ExcelChart SetSeriesTrendline(int seriesIndex, OfficeChartTrendline? trendline) {
            ArgumentOutOfRangeException.ThrowIfNegative(seriesIndex);
            if (trendline != null) ValidateTrendline(trendline);

            bool applied = ApplySeriesByIndex(seriesIndex, (OfficeXmlNode series) => ApplyTrendline(series, trendline));
            if (!applied) {
                throw new InvalidOperationException($"Series index {seriesIndex} was not found.");
            }

            Save();
            return this;
        }

        /// <summary>
        /// Adds, replaces or removes the trendline of the chart series with this name.
        /// </summary>
        /// <param name="seriesName">The series name.</param>
        /// <param name="trendline">The trendline to draw, or null to remove the series' trendlines.</param>
        /// <param name="ignoreCase">Whether the name is matched without regard to case.</param>
        public ExcelChart SetSeriesTrendline(string seriesName, OfficeChartTrendline? trendline, bool ignoreCase = true) {
            ArgumentNullException.ThrowIfNull(seriesName);
            if (trendline != null) ValidateTrendline(trendline);

            bool applied = ApplySeriesByName(seriesName, ignoreCase, (OfficeXmlNode series) => ApplyTrendline(series, trendline));
            if (!applied) {
                throw new InvalidOperationException($"Series '{seriesName}' was not found.");
            }

            Save();
            return this;
        }

        private static void ValidateTrendline(OfficeChartTrendline trendline) =>
            ValidateTrendline(trendline.Type, trendline.Order, trendline.Period, ForecastOrNull(trendline.Forward),
                ForecastOrNull(trendline.Backward), trendline.Color, trendline.Width);

        private static double? ForecastOrNull(double value) => value > 0D ? value : null;

        private static void ApplyTrendline(OfficeXmlNode series, OfficeChartTrendline? trendline) {
            if (trendline == null) {
                series.RemoveChildren(C, "trendline");
                return;
            }
            ApplyTrendline(series, trendline.Type, trendline.Order, trendline.Period, ForecastOrNull(trendline.Forward),
                ForecastOrNull(trendline.Backward), trendline.Intercept, trendline.DisplayEquation, trendline.DisplayRSquared,
                trendline.Color, trendline.Width);
        }

        private static void ApplyPointFill(OfficeXmlNode series, int pointIndex, OfficeColor color) {
            OfficeXmlNode point = EnsureDataPoint(series, pointIndex);
            OfficeXmlNode existing = point.Child(C, "spPr");
            OfficeXmlNode props = existing.Exists ? existing : point.AddOrdered(point.New(C, "spPr"), CDPtView.Order);
            ApplySolidFill(props, color);
        }

        private static OfficeXmlNode EnsureDataPoint(OfficeXmlNode series, int pointIndex) {
            foreach (OfficeXmlNode existing in series.Children(C, "dPt")) {
                uint? existingIndex = existing.Child(C, "idx").UInt32Val();
                if (existingIndex.HasValue && existingIndex.Value == (uint)pointIndex) {
                    return existing;
                }
            }

            OfficeXmlNode point = NewDataPoint(series);
            point.Append(point.NewVal(C, "idx", (uint)pointIndex));
            OfficeOpenXmlChartPointStyles.KeepNegativeFill(point, series);
            OfficeXmlNode insertBefore = OfficeXmlNode.None;
            foreach (OfficeXmlNode existing in series.Children(C, "dPt")) {
                uint? existingIndex = existing.Child(C, "idx").UInt32Val();
                if (existingIndex.HasValue && existingIndex.Value > (uint)pointIndex) {
                    insertBefore = existing;
                    break;
                }
            }
            if (insertBefore.IsNone) insertBefore = FirstExistingChild(series, SeriesChildrenAfterDataPoint);
            return EnsureSeriesChildPosition(series, point, insertBefore);
        }

    }
}
