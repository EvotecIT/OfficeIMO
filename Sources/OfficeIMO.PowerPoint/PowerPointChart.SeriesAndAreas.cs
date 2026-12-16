using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint {
        //     Represents a chart on a slide.
        public partial class PowerPointChart : PowerPointShape {
        /// <summary>
        ///     Sets chart area fill/line styling.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal PowerPointChart SetChartAreaStyle(OfficeColor? fillColor = null, OfficeColor? lineColor = null,
            OfficeLength? lineWidth = null, bool noFill = false, bool noLine = false) {
            ValidateAreaStyle(fillColor, lineColor, lineWidth, noFill, noLine);

            OfficeXmlNode chartSpace = ChartSpaceNode;
            if (chartSpace.IsNone) {
                return this;
            }

            OfficeXmlNode props = chartSpace.Child(CNs, "spPr");
            if (props.IsNone) {
                props = InsertChartSpaceShapeProperties(chartSpace, chartSpace.CreateElement(CNs, "spPr"));
            }
            ApplyAreaStyle(props, fillColor, lineColor, lineWidth, noFill, noLine);

            MarkChartEdited();
            return this;
        }

        /// <summary>
        ///     Sets plot area fill/line styling.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal PowerPointChart SetPlotAreaStyle(OfficeColor? fillColor = null, OfficeColor? lineColor = null,
            OfficeLength? lineWidth = null, bool noFill = false, bool noLine = false) {
            ValidateAreaStyle(fillColor, lineColor, lineWidth, noFill, noLine);

            OfficeXmlNode plotArea = PlotAreaNode;
            if (plotArea.IsNone) {
                return this;
            }

            OfficeXmlNode props = plotArea.Child(CNs, "spPr");
            if (props.IsNone) {
                props = InsertPlotAreaShapeProperties(plotArea, plotArea.CreateElement(CNs, "spPr"));
            }
            ApplyAreaStyle(props, fillColor, lineColor, lineWidth, noFill, noLine);

            MarkChartEdited();
            return this;
        }

        /// <summary>
        ///     Adds, replaces or, with a null <paramref name="trendline" />, removes the trendline of a chart series.
        /// </summary>
        /// <param name="seriesIndex">The zero-based series index in plot order.</param>
        /// <param name="trendline">The trendline, or null to remove it.</param>
#pragma warning disable RS0026 // The series is chosen by index or by name; the overloads take different first arguments.
        public PowerPointChart SetSeriesTrendline(int seriesIndex, OfficeChartTrendline? trendline) {
#pragma warning restore RS0026
            ArgumentOutOfRangeException.ThrowIfNegative(seriesIndex);
            Action<OfficeXmlNode> apply = TrendlineEdit(trendline);
            if (!ApplySeriesByIndex(seriesIndex, apply)) {
                throw new InvalidOperationException($"Series index {seriesIndex} was not found.");
            }

            MarkChartEdited();
            return this;
        }

        /// <summary>
        ///     Adds, replaces or, with a null <paramref name="trendline" />, removes the trendline of a chart series.
        /// </summary>
        /// <param name="seriesName">The series name.</param>
        /// <param name="trendline">The trendline, or null to remove it.</param>
        /// <param name="ignoreCase">Whether the series name is matched ignoring case.</param>
#pragma warning disable RS0026 // The series is chosen by index or by name; the overloads take different first arguments.
        public PowerPointChart SetSeriesTrendline(string seriesName, OfficeChartTrendline? trendline, bool ignoreCase = true) {
#pragma warning restore RS0026
            ArgumentNullException.ThrowIfNull(seriesName);
            Action<OfficeXmlNode> apply = TrendlineEdit(trendline);
            if (!ApplySeriesByName(seriesName, ignoreCase, apply)) {
                throw new InvalidOperationException($"Series '{seriesName}' was not found.");
            }

            MarkChartEdited();
            return this;
        }

        // Validates the trendline before any series changes.
        private Action<OfficeXmlNode> TrendlineEdit(OfficeChartTrendline? trendline) {
            if (trendline == null) return series => series.RemoveChildren(CNs, "trendline");
            double? forward = trendline.Forward > 0D ? trendline.Forward : null;
            double? backward = trendline.Backward > 0D ? trendline.Backward : null;
            ValidateTrendline(trendline.Type, trendline.Order, trendline.Period, forward, backward, trendline.Color, trendline.Width);
            return series => ApplyTrendline(series, trendline.Type, trendline.Order, trendline.Period, forward, backward,
                trendline.Intercept, trendline.DisplayEquation, trendline.DisplayRSquared, trendline.Color, trendline.Width);
        }

        private PowerPointChart ClearValueAxisDisplayUnits(Func<OfficeXmlNode, bool>? predicate) {
            OfficeXmlNode axis = FindAxis(ValueAxisName, predicate);
            if (axis.IsNone) {
                return this;
            }

            OfficeXmlNode displayUnits = axis.Child(CNs, "dispUnits");
            if (displayUnits.Exists) displayUnits.Remove();
            MarkChartEdited();
            return this;
        }

        private PowerPointChart ApplyToAllDataLabels(Action<OfficeXmlNode> apply) {
            OfficeXmlNode plotArea = PlotAreaNode;
            if (plotArea.IsNone) {
                return this;
            }

            foreach (OfficeXmlNode chartGroup in DataLabelGroups(plotArea)) {
                apply(EnsureDataLabels(chartGroup));
            }

            MarkChartEdited();
            return this;
        }

        /// <summary>
        ///     Sets the category axis orientation (normal or reversed order).
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal PowerPointChart SetCategoryAxisReverseOrder(bool reverseOrder = true, OfficeChartAxisGroup axisGroup = OfficeChartAxisGroup.Primary) {
            OfficeXmlNode axis = FindAxis(CategoryAxisName, AxisInGroup(CategoryAxisName, axisGroup));
            if (axis.IsNone) {
                return this;
            }

            OfficeXmlNode scaling = EnsureScaling(axis);
            ReplaceValChild(scaling, "orientation", reverseOrder ? "maxMin" : "minMax");
            MarkChartEdited();
            return this;
        }

        /// <summary>
        ///     Sets value axis scale parameters.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal PowerPointChart SetValueAxisScale(double? minimum = null, double? maximum = null,
            double? majorUnit = null, double? minorUnit = null, double? logBase = null,
            bool? reverseOrder = null, OfficeChartAxisGroup axisGroup = OfficeChartAxisGroup.Primary) {
            ValidateAxisScale(minimum, maximum, majorUnit, minorUnit, null, logBase);

            OfficeXmlNode axis = FindAxis(ValueAxisName, AxisInGroup(ValueAxisName, axisGroup));
            if (axis.IsNone) {
                return this;
            }

            ApplyAxisScale(axis, minimum, maximum, majorUnit, minorUnit, reverseOrder, null, logBase);
            MarkChartEdited();
            return this;
        }

        /// <summary>
        ///     Sets where the category axis crosses the value axis.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal PowerPointChart SetCategoryAxisCrossing(OfficeChartAxisCrossingPosition crosses, double? crossesAt = null, OfficeChartAxisGroup axisGroup = OfficeChartAxisGroup.Primary) {
            if (crossesAt != null && (double.IsNaN(crossesAt.Value) || double.IsInfinity(crossesAt.Value))) {
                throw new ArgumentOutOfRangeException(nameof(crossesAt));
            }

            OfficeXmlNode axis = FindAxis(CategoryAxisName, AxisInGroup(CategoryAxisName, axisGroup));
            if (axis.IsNone) {
                return this;
            }

            ApplyAxisCrossing(axis, crosses, crossesAt);
            MarkChartEdited();
            return this;
        }

        /// <summary>
        ///     Sets where the value axis crosses the category axis.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal PowerPointChart SetValueAxisCrossing(OfficeChartAxisCrossingPosition crosses, double? crossesAt = null, OfficeChartAxisGroup axisGroup = OfficeChartAxisGroup.Primary) {
            if (crossesAt != null && (double.IsNaN(crossesAt.Value) || double.IsInfinity(crossesAt.Value))) {
                throw new ArgumentOutOfRangeException(nameof(crossesAt));
            }

            OfficeXmlNode axis = FindAxis(ValueAxisName, AxisInGroup(ValueAxisName, axisGroup));
            if (axis.IsNone) {
                return this;
            }

            ValidateCrossesAtForAxis(axis, crossesAt);
            ApplyAxisCrossing(axis, crosses, crossesAt);
            MarkChartEdited();
            return this;
        }

        /// <summary>
        ///     Sets scatter chart X-axis scale (bottom value axis).
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal PowerPointChart SetScatterXAxisScale(double? minimum = null, double? maximum = null,
            double? majorUnit = null, double? minorUnit = null, bool? reverseOrder = null,
            double? logBase = null) {
            ValidateAxisScale(minimum, maximum, majorUnit, minorUnit, null, logBase);

            OfficeXmlNode plotArea = PlotAreaNode;
            if (plotArea.IsNone) {
                return this;
            }

            OfficeXmlNode axis = ResolveScatterXAxis(plotArea);
            if (axis.IsNone) {
                return this;
            }

            ApplyAxisScale(axis, minimum, maximum, majorUnit, minorUnit, reverseOrder, null, logBase);
            MarkChartEdited();
            return this;
        }

        /// <summary>
        ///     Sets scatter chart Y-axis scale (left value axis).
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal PowerPointChart SetScatterYAxisScale(double? minimum = null, double? maximum = null,
            double? majorUnit = null, double? minorUnit = null, bool? reverseOrder = null,
            double? logBase = null) {
            ValidateAxisScale(minimum, maximum, majorUnit, minorUnit, null, logBase);

            OfficeXmlNode plotArea = PlotAreaNode;
            if (plotArea.IsNone) {
                return this;
            }

            OfficeXmlNode axis = ResolveScatterYAxis(plotArea);
            if (axis.IsNone) {
                return this;
            }

            ApplyAxisScale(axis, minimum, maximum, majorUnit, minorUnit, reverseOrder, null, logBase);
            MarkChartEdited();
            return this;
        }

        /// <summary>
        ///     Sets where the scatter X-axis crosses the Y-axis.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal PowerPointChart SetScatterXAxisCrossing(OfficeChartAxisCrossingPosition? crosses = null, double? crossesAt = null) {
            if (crossesAt != null && (double.IsNaN(crossesAt.Value) || double.IsInfinity(crossesAt.Value))) {
                throw new ArgumentOutOfRangeException(nameof(crossesAt));
            }

            OfficeXmlNode plotArea = PlotAreaNode;
            if (plotArea.IsNone) {
                return this;
            }

            OfficeXmlNode axis = ResolveScatterXAxis(plotArea);
            if (axis.IsNone) {
                return this;
            }

            ValidateCrossesAtForAxis(axis, crossesAt);
            ApplyAxisCrossing(axis, crosses ?? OfficeChartAxisCrossingPosition.AutoZero, crossesAt);
            MarkChartEdited();
            return this;
        }

        /// <summary>
        ///     Sets where the scatter Y-axis crosses the X-axis.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal PowerPointChart SetScatterYAxisCrossing(OfficeChartAxisCrossingPosition? crosses = null, double? crossesAt = null) {
            if (crossesAt != null && (double.IsNaN(crossesAt.Value) || double.IsInfinity(crossesAt.Value))) {
                throw new ArgumentOutOfRangeException(nameof(crossesAt));
            }

            OfficeXmlNode plotArea = PlotAreaNode;
            if (plotArea.IsNone) {
                return this;
            }

            OfficeXmlNode axis = ResolveScatterYAxis(plotArea);
            if (axis.IsNone) {
                return this;
            }

            ValidateCrossesAtForAxis(axis, crossesAt);
            ApplyAxisCrossing(axis, crosses ?? OfficeChartAxisCrossingPosition.AutoZero, crossesAt);
            MarkChartEdited();
            return this;
        }

        // A pie or doughnut series fill colours every slice in PowerPoint, while other renderers
        // keeps varying the slices when c:varyColors stays on. Turning it off, as PowerPoint
        // does when a series fill is chosen, makes every renderer draw the same chart.
        private static void UseSeriesColorForEverySlice(OfficeXmlNode series) {
            if (SeriesKind(series) != ChartSeriesKind.Pie) return;
            OfficeXmlNode varyColors = series.Parent.Child(CNs, "varyColors");
            if (varyColors.Exists) varyColors.SetBooleanAttribute("val", false);
        }

        /// <summary>
        ///     Sets the fill color for a chart series by index.
        /// </summary>
        public PowerPointChart SetSeriesFillColor(int seriesIndex, OfficeColor color) {
            ArgumentOutOfRangeException.ThrowIfNegative(seriesIndex);

            bool applied = ApplySeriesByIndex(seriesIndex, series => {
                OfficeXmlNode props = EnsureChartShapeProperties(series);
                ApplySolidFill(props, color);
                OfficeOpenXmlChartAutomaticColors.ClearAutomaticSeriesColor(series);
                UseSeriesColorForEverySlice(series);
            });

            if (!applied) {
                throw new InvalidOperationException($"Series index {seriesIndex} was not found.");
            }

            MarkChartEdited();
            return this;
        }

        /// <summary>
        ///     Sets the fill color for a chart series by name.
        /// </summary>
        public PowerPointChart SetSeriesFillColor(string seriesName, OfficeColor color, bool ignoreCase = true) {
            ArgumentNullException.ThrowIfNull(seriesName);

            bool applied = ApplySeriesByName(seriesName, ignoreCase, series => {
                OfficeXmlNode props = EnsureChartShapeProperties(series);
                ApplySolidFill(props, color);
                OfficeOpenXmlChartAutomaticColors.ClearAutomaticSeriesColor(series);
                UseSeriesColorForEverySlice(series);
            });

            if (!applied) {
                throw new InvalidOperationException($"Series '{seriesName}' was not found.");
            }

            MarkChartEdited();
            return this;
        }

        /// <summary>
        ///     Sets the line color for a chart series by index.
        /// </summary>
#pragma warning disable RS0026 // Existing overload family; only the color type or font-family parameter names changed.
        public PowerPointChart SetSeriesLineColor(int seriesIndex, OfficeColor color, OfficeLength? width = null) {
#pragma warning restore RS0026
            ArgumentOutOfRangeException.ThrowIfNegative(seriesIndex);

            bool applied = ApplySeriesByIndex(seriesIndex, series => {
                OfficeXmlNode props = EnsureChartShapeProperties(series);
                ApplyLine(props, color, width);
                OfficeOpenXmlChartAutomaticColors.ClearAutomaticSeriesColor(series);
            });

            if (!applied) {
                throw new InvalidOperationException($"Series index {seriesIndex} was not found.");
            }

            MarkChartEdited();
            return this;
        }

        /// <summary>
        ///     Sets the line color for a chart series by name.
        /// </summary>
#pragma warning disable RS0026 // Existing overload family; only the color type or font-family parameter names changed.
        public PowerPointChart SetSeriesLineColor(string seriesName, OfficeColor color, OfficeLength? width = null, bool ignoreCase = true) {
#pragma warning restore RS0026
            ArgumentNullException.ThrowIfNull(seriesName);

            bool applied = ApplySeriesByName(seriesName, ignoreCase, series => {
                OfficeXmlNode props = EnsureChartShapeProperties(series);
                ApplyLine(props, color, width);
                OfficeOpenXmlChartAutomaticColors.ClearAutomaticSeriesColor(series);
            });

            if (!applied) {
                throw new InvalidOperationException($"Series '{seriesName}' was not found.");
            }

            MarkChartEdited();
            return this;
        }

        /// <summary>
        ///     Sets the marker style for a chart series by index.
        /// </summary>
#pragma warning disable RS0026 // Existing overload family; only the color type or font-family parameter names changed.
        public PowerPointChart SetSeriesMarker(int seriesIndex, OfficeChartMarkerShape style, OfficeLength? size = null, OfficeColor? fillColor = null, OfficeColor? lineColor = null, OfficeLength? lineWidth = null) {
#pragma warning restore RS0026
            ArgumentOutOfRangeException.ThrowIfNegative(seriesIndex);
            if (size.HasValue && (size.Value < OfficeLength.Points(1) || size.Value > OfficeLength.Points(72))) {
                throw new ArgumentOutOfRangeException(nameof(size), "Marker size must be between 1 and 72.");
            }

            bool applied = ApplySeriesMarkerByIndex(seriesIndex, marker => {
                ApplyMarker(marker, style, size, fillColor, lineColor, lineWidth);
            });

            if (!applied) {
                throw new InvalidOperationException($"Series index {seriesIndex} was not found.");
            }

            MarkChartEdited();
            return this;
        }

        /// <summary>
        ///     Sets the marker style for a chart series by name.
        /// </summary>
#pragma warning disable RS0026 // Existing overload family; only the color type or font-family parameter names changed.
        public PowerPointChart SetSeriesMarker(string seriesName, OfficeChartMarkerShape style, OfficeLength? size = null, OfficeColor? fillColor = null, OfficeColor? lineColor = null, OfficeLength? lineWidth = null, bool ignoreCase = true) {
#pragma warning restore RS0026
            ArgumentNullException.ThrowIfNull(seriesName);
            if (size.HasValue && (size.Value < OfficeLength.Points(1) || size.Value > OfficeLength.Points(72))) {
                throw new ArgumentOutOfRangeException(nameof(size), "Marker size must be between 1 and 72.");
            }

            bool applied = ApplySeriesMarkerByName(seriesName, ignoreCase, marker => {
                ApplyMarker(marker, style, size, fillColor, lineColor, lineWidth);
            });

            if (!applied) {
                throw new InvalidOperationException($"Series '{seriesName}' was not found.");
            }

            MarkChartEdited();
            return this;
        }

    }
}
