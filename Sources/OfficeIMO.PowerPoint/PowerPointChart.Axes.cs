using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint {
        //     Represents a chart on a slide.
        [PowerForge.Fluent.Fluent, PowerForge.Fluent.FluentScope]
        public partial class PowerPointChart : PowerPointShape {
        /// <summary>
        ///     Sets the category axis title.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal PowerPointChart SetCategoryAxisTitle(string title, OfficeChartAxisGroup axisGroup = OfficeChartAxisGroup.Primary) {
            return SetAxisTitle(CategoryAxisName, title, predicate: AxisInGroup(CategoryAxisName, axisGroup));
        }

        /// <summary>
        ///     Sets the value axis title.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal PowerPointChart SetValueAxisTitle(string title, OfficeChartAxisGroup axisGroup = OfficeChartAxisGroup.Primary) {
            return SetAxisTitle(ValueAxisName, title, predicate: AxisInGroup(ValueAxisName, axisGroup));
        }

        /// <summary>
        ///     Sets the category axis title text style.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal PowerPointChart SetCategoryAxisTitleTextStyle(OfficeLength? fontSize = null, bool? bold = null,
            bool? italic = null, OfficeColor? color = null, string? fontFamily = null, OfficeChartAxisGroup axisGroup = OfficeChartAxisGroup.Primary) {
            return SetAxisTitleTextStyle(CategoryAxisName, fontSize, bold, italic, color, fontFamily, predicate: AxisInGroup(CategoryAxisName, axisGroup));
        }

        /// <summary>
        ///     Clears the category axis title text style.
        /// </summary>
        public PowerPointChart ClearCategoryAxisTitleTextStyle(OfficeChartAxisGroup axisGroup = OfficeChartAxisGroup.Primary) {
            return ClearAxisTitleTextStyle(CategoryAxisName, predicate: AxisInGroup(CategoryAxisName, axisGroup));
        }

        /// <summary>
        ///     Sets the value axis title text style.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal PowerPointChart SetValueAxisTitleTextStyle(OfficeLength? fontSize = null, bool? bold = null,
            bool? italic = null, OfficeColor? color = null, string? fontFamily = null, OfficeChartAxisGroup axisGroup = OfficeChartAxisGroup.Primary) {
            return SetAxisTitleTextStyle(ValueAxisName, fontSize, bold, italic, color, fontFamily, predicate: AxisInGroup(ValueAxisName, axisGroup));
        }

        /// <summary>
        ///     Clears the value axis title text style.
        /// </summary>
        public PowerPointChart ClearValueAxisTitleTextStyle(OfficeChartAxisGroup axisGroup = OfficeChartAxisGroup.Primary) {
            return ClearAxisTitleTextStyle(ValueAxisName, predicate: AxisInGroup(ValueAxisName, axisGroup));
        }

        /// <summary>
        ///     Sets the category axis label text style.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal PowerPointChart SetCategoryAxisLabelTextStyle(OfficeLength? fontSize = null, bool? bold = null,
            bool? italic = null, OfficeColor? color = null, string? fontFamily = null, OfficeChartAxisGroup axisGroup = OfficeChartAxisGroup.Primary) {
            return SetAxisLabelTextStyle(CategoryAxisName, fontSize, bold, italic, color, fontFamily, predicate: AxisInGroup(CategoryAxisName, axisGroup));
        }

        /// <summary>
        ///     Clears the category axis label text style.
        /// </summary>
        public PowerPointChart ClearCategoryAxisLabelTextStyle(OfficeChartAxisGroup axisGroup = OfficeChartAxisGroup.Primary) {
            return ClearAxisLabelTextStyle(CategoryAxisName, predicate: AxisInGroup(CategoryAxisName, axisGroup));
        }

        /// <summary>
        ///     Sets the value axis label text style.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal PowerPointChart SetValueAxisLabelTextStyle(OfficeLength? fontSize = null, bool? bold = null,
            bool? italic = null, OfficeColor? color = null, string? fontFamily = null, OfficeChartAxisGroup axisGroup = OfficeChartAxisGroup.Primary) {
            return SetAxisLabelTextStyle(ValueAxisName, fontSize, bold, italic, color, fontFamily, predicate: AxisInGroup(ValueAxisName, axisGroup));
        }

        /// <summary>
        ///     Clears the value axis label text style.
        /// </summary>
        public PowerPointChart ClearValueAxisLabelTextStyle(OfficeChartAxisGroup axisGroup = OfficeChartAxisGroup.Primary) {
            return ClearAxisLabelTextStyle(ValueAxisName, predicate: AxisInGroup(ValueAxisName, axisGroup));
        }

        /// <summary>
        ///     Sets the category axis label rotation in degrees (-90..90).
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal PowerPointChart SetCategoryAxisLabelRotation(double rotationDegrees, OfficeChartAxisGroup axisGroup = OfficeChartAxisGroup.Primary) {
            return SetAxisLabelRotation(CategoryAxisName, rotationDegrees, predicate: AxisInGroup(CategoryAxisName, axisGroup));
        }

        /// <summary>
        ///     Sets the value axis label rotation in degrees (-90..90).
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal PowerPointChart SetValueAxisLabelRotation(double rotationDegrees, OfficeChartAxisGroup axisGroup = OfficeChartAxisGroup.Primary) {
            return SetAxisLabelRotation(ValueAxisName, rotationDegrees, predicate: AxisInGroup(ValueAxisName, axisGroup));
        }

        /// <summary>
        ///     Sets the category axis tick label position.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal PowerPointChart SetCategoryAxisTickLabelPosition(OfficeChartAxisTickLabelPosition position, OfficeChartAxisGroup axisGroup = OfficeChartAxisGroup.Primary) {
            return SetAxisTickLabelPosition(CategoryAxisName, position, predicate: AxisInGroup(CategoryAxisName, axisGroup));
        }

        /// <summary>
        ///     Sets the value axis tick label position.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal PowerPointChart SetValueAxisTickLabelPosition(OfficeChartAxisTickLabelPosition position, OfficeChartAxisGroup axisGroup = OfficeChartAxisGroup.Primary) {
            return SetAxisTickLabelPosition(ValueAxisName, position, predicate: AxisInGroup(ValueAxisName, axisGroup));
        }

        /// <summary>
        ///     Sets category axis gridlines visibility and optional styling.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal PowerPointChart SetCategoryAxisGridlines(bool showMajor = true, bool showMinor = false,
            OfficeColor? lineColor = null, OfficeLength? lineWidth = null, OfficeChartAxisGroup axisGroup = OfficeChartAxisGroup.Primary) {
            return SetAxisGridlines(CategoryAxisName, showMajor, showMinor, lineColor, lineWidth, predicate: AxisInGroup(CategoryAxisName, axisGroup));
        }

        /// <summary>
        ///     Clears category axis gridlines.
        /// </summary>
        public PowerPointChart ClearCategoryAxisGridlines(OfficeChartAxisGroup axisGroup = OfficeChartAxisGroup.Primary) {
            return ClearAxisGridlines(CategoryAxisName, predicate: AxisInGroup(CategoryAxisName, axisGroup));
        }

        /// <summary>
        ///     Sets value axis gridlines visibility and optional styling.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal PowerPointChart SetValueAxisGridlines(bool showMajor = true, bool showMinor = false,
            OfficeColor? lineColor = null, OfficeLength? lineWidth = null, OfficeChartAxisGroup axisGroup = OfficeChartAxisGroup.Primary) {
            return SetAxisGridlines(ValueAxisName, showMajor, showMinor, lineColor, lineWidth, predicate: AxisInGroup(ValueAxisName, axisGroup));
        }

        /// <summary>
        ///     Clears value axis gridlines.
        /// </summary>
        public PowerPointChart ClearValueAxisGridlines(OfficeChartAxisGroup axisGroup = OfficeChartAxisGroup.Primary) {
            return ClearAxisGridlines(ValueAxisName, predicate: AxisInGroup(ValueAxisName, axisGroup));
        }

        /// <summary>
        ///     Sets scatter chart X-axis gridlines visibility and optional styling.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal PowerPointChart SetScatterXAxisGridlines(bool showMajor = true, bool showMinor = false,
            OfficeColor? lineColor = null, OfficeLength? lineWidth = null) {
            if (!CanResolveScatterAxis(ResolveScatterXAxis)) {
                return this;
            }

            return SetAxisGridlines(ValueAxisName, showMajor, showMinor, lineColor, lineWidth,
                IsBottomAxis);
        }

        /// <summary>
        ///     Clears scatter chart X-axis gridlines.
        /// </summary>
        public PowerPointChart ClearScatterXAxisGridlines() {
            if (!CanResolveScatterAxis(ResolveScatterXAxis)) {
                return this;
            }

            return ClearAxisGridlines(ValueAxisName, IsBottomAxis);
        }

        /// <summary>
        ///     Sets scatter chart Y-axis gridlines visibility and optional styling.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal PowerPointChart SetScatterYAxisGridlines(bool showMajor = true, bool showMinor = false,
            OfficeColor? lineColor = null, OfficeLength? lineWidth = null) {
            if (!CanResolveScatterAxis(ResolveScatterYAxis)) {
                return this;
            }

            return SetAxisGridlines(ValueAxisName, showMajor, showMinor, lineColor, lineWidth,
                IsLeftAxis);
        }

        /// <summary>
        ///     Clears scatter chart Y-axis gridlines.
        /// </summary>
        public PowerPointChart ClearScatterYAxisGridlines() {
            if (!CanResolveScatterAxis(ResolveScatterYAxis)) {
                return this;
            }

            return ClearAxisGridlines(ValueAxisName, IsLeftAxis);
        }

        /// <summary>
        ///     Sets the scatter chart X-axis title.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal PowerPointChart SetScatterXAxisTitle(string title) {
            if (!CanResolveScatterAxis(ResolveScatterXAxis)) {
                return this;
            }

            return SetAxisTitle(ValueAxisName, title, IsBottomAxis);
        }

        /// <summary>
        ///     Sets the scatter chart Y-axis title.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal PowerPointChart SetScatterYAxisTitle(string title) {
            if (!CanResolveScatterAxis(ResolveScatterYAxis)) {
                return this;
            }

            return SetAxisTitle(ValueAxisName, title, IsLeftAxis);
        }

        /// <summary>
        ///     Sets the scatter chart X-axis title text style.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal PowerPointChart SetScatterXAxisTitleTextStyle(OfficeLength? fontSize = null, bool? bold = null,
            bool? italic = null, OfficeColor? color = null, string? fontFamily = null) {
            if (!CanResolveScatterAxis(ResolveScatterXAxis)) {
                return this;
            }

            return SetAxisTitleTextStyle(ValueAxisName, fontSize, bold, italic, color, fontFamily,
                IsBottomAxis);
        }

        /// <summary>
        ///     Sets the scatter chart Y-axis title text style.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal PowerPointChart SetScatterYAxisTitleTextStyle(OfficeLength? fontSize = null, bool? bold = null,
            bool? italic = null, OfficeColor? color = null, string? fontFamily = null) {
            if (!CanResolveScatterAxis(ResolveScatterYAxis)) {
                return this;
            }

            return SetAxisTitleTextStyle(ValueAxisName, fontSize, bold, italic, color, fontFamily,
                IsLeftAxis);
        }

        /// <summary>
        ///     Clears the scatter chart X-axis title text style.
        /// </summary>
        public PowerPointChart ClearScatterXAxisTitleTextStyle() {
            if (!CanResolveScatterAxis(ResolveScatterXAxis)) {
                return this;
            }

            return ClearAxisTitleTextStyle(ValueAxisName, IsBottomAxis);
        }

        /// <summary>
        ///     Clears the scatter chart Y-axis title text style.
        /// </summary>
        public PowerPointChart ClearScatterYAxisTitleTextStyle() {
            if (!CanResolveScatterAxis(ResolveScatterYAxis)) {
                return this;
            }

            return ClearAxisTitleTextStyle(ValueAxisName, IsLeftAxis);
        }

        /// <summary>
        ///     Sets the scatter chart X-axis label text style.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal PowerPointChart SetScatterXAxisLabelTextStyle(OfficeLength? fontSize = null, bool? bold = null,
            bool? italic = null, OfficeColor? color = null, string? fontFamily = null) {
            if (!CanResolveScatterAxis(ResolveScatterXAxis)) {
                return this;
            }

            return SetAxisLabelTextStyle(ValueAxisName, fontSize, bold, italic, color, fontFamily,
                IsBottomAxis);
        }

        /// <summary>
        ///     Clears the scatter chart X-axis label text style.
        /// </summary>
        public PowerPointChart ClearScatterXAxisLabelTextStyle() {
            if (!CanResolveScatterAxis(ResolveScatterXAxis)) {
                return this;
            }

            return ClearAxisLabelTextStyle(ValueAxisName, IsBottomAxis);
        }

        /// <summary>
        ///     Sets the scatter chart Y-axis label text style.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal PowerPointChart SetScatterYAxisLabelTextStyle(OfficeLength? fontSize = null, bool? bold = null,
            bool? italic = null, OfficeColor? color = null, string? fontFamily = null) {
            if (!CanResolveScatterAxis(ResolveScatterYAxis)) {
                return this;
            }

            return SetAxisLabelTextStyle(ValueAxisName, fontSize, bold, italic, color, fontFamily,
                IsLeftAxis);
        }

        /// <summary>
        ///     Clears the scatter chart Y-axis label text style.
        /// </summary>
        public PowerPointChart ClearScatterYAxisLabelTextStyle() {
            if (!CanResolveScatterAxis(ResolveScatterYAxis)) {
                return this;
            }

            return ClearAxisLabelTextStyle(ValueAxisName, IsLeftAxis);
        }

        /// <summary>
        ///     Sets the scatter chart X-axis label rotation in degrees (-90..90).
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal PowerPointChart SetScatterXAxisLabelRotation(double rotationDegrees) {
            if (!CanResolveScatterAxis(ResolveScatterXAxis)) {
                return this;
            }

            return SetAxisLabelRotation(ValueAxisName, rotationDegrees, IsBottomAxis);
        }

        /// <summary>
        ///     Sets the scatter chart Y-axis label rotation in degrees (-90..90).
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal PowerPointChart SetScatterYAxisLabelRotation(double rotationDegrees) {
            if (!CanResolveScatterAxis(ResolveScatterYAxis)) {
                return this;
            }

            return SetAxisLabelRotation(ValueAxisName, rotationDegrees, IsLeftAxis);
        }

        /// <summary>
        ///     Sets the scatter chart X-axis tick label position.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal PowerPointChart SetScatterXAxisTickLabelPosition(OfficeChartAxisTickLabelPosition position) {
            if (!CanResolveScatterAxis(ResolveScatterXAxis)) {
                return this;
            }

            return SetAxisTickLabelPosition(ValueAxisName, position, IsBottomAxis);
        }

        /// <summary>
        ///     Sets the scatter chart Y-axis tick label position.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal PowerPointChart SetScatterYAxisTickLabelPosition(OfficeChartAxisTickLabelPosition position) {
            if (!CanResolveScatterAxis(ResolveScatterYAxis)) {
                return this;
            }

            return SetAxisTickLabelPosition(ValueAxisName, position, IsLeftAxis);
        }

        /// <summary>
        ///     Sets how the value axis crosses between categories.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal PowerPointChart SetValueAxisCrossBetween(OfficeChartAxisCrossBetween between, OfficeChartAxisGroup axisGroup = OfficeChartAxisGroup.Primary) {
            OfficeXmlNode axis = FindAxis(ValueAxisName, AxisInGroup(ValueAxisName, axisGroup));
            if (axis.IsNone) {
                return this;
            }

            ReplaceValueAxisCrossBetween(axis, between.ToOpenXmlToken());
            MarkChartEdited();
            return this;
        }

        /// <summary>
        ///     Sets the category axis number format.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal PowerPointChart SetCategoryAxisNumberFormat(string formatCode, bool sourceLinked = false, OfficeChartAxisGroup axisGroup = OfficeChartAxisGroup.Primary) {
            return SetAxisNumberFormat(CategoryAxisName, formatCode, sourceLinked, predicate: AxisInGroup(CategoryAxisName, axisGroup));
        }

        /// <summary>
        ///     Sets the value axis number format.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal PowerPointChart SetValueAxisNumberFormat(string formatCode, bool sourceLinked = false, OfficeChartAxisGroup axisGroup = OfficeChartAxisGroup.Primary) {
            return SetAxisNumberFormat(ValueAxisName, formatCode, sourceLinked, predicate: AxisInGroup(ValueAxisName, axisGroup));
        }

        /// <summary>
        ///     Sets the scatter chart X-axis number format.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal PowerPointChart SetScatterXAxisNumberFormat(string formatCode, bool sourceLinked = false) {
            if (!CanResolveScatterAxis(ResolveScatterXAxis)) {
                return this;
            }

            return SetAxisNumberFormat(ValueAxisName, formatCode, sourceLinked,
                IsBottomAxis);
        }

        /// <summary>
        ///     Sets the scatter chart Y-axis number format.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal PowerPointChart SetScatterYAxisNumberFormat(string formatCode, bool sourceLinked = false) {
            if (!CanResolveScatterAxis(ResolveScatterYAxis)) {
                return this;
            }

            return SetAxisNumberFormat(ValueAxisName, formatCode, sourceLinked,
                IsLeftAxis);
        }

        /// <summary>
        ///     Sets display units for the scatter chart X-axis.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal PowerPointChart SetScatterXAxisDisplayUnits(OfficeChartDisplayUnit unit, bool showLabel = true) {
            if (!CanResolveScatterAxis(ResolveScatterXAxis)) {
                return this;
            }

            return SetValueAxisDisplayUnitsCore(displayUnits => SetBuiltInDisplayUnit(displayUnits, unit), showLabel, null, IsBottomAxis);
        }

        /// <summary>
        ///     Sets display units for the scatter chart X-axis with custom label text.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal PowerPointChart SetScatterXAxisDisplayUnits(OfficeChartDisplayUnit unit, string labelText, bool showLabel = true) {
            ArgumentException.ThrowIfNullOrWhiteSpace(labelText);
            if (!CanResolveScatterAxis(ResolveScatterXAxis)) {
                return this;
            }

            return SetValueAxisDisplayUnitsCore(displayUnits => SetBuiltInDisplayUnit(displayUnits, unit), showLabel, labelText, IsBottomAxis);
        }

        /// <summary>
        ///     Sets custom display units for the scatter chart X-axis.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal PowerPointChart SetScatterXAxisDisplayUnits(double customUnit, bool showLabel = true) {
            if (!IsFinite(customUnit) || customUnit <= 0) {
                throw new ArgumentOutOfRangeException(nameof(customUnit));
            }
            if (!CanResolveScatterAxis(ResolveScatterXAxis)) {
                return this;
            }

            return SetValueAxisDisplayUnitsCore(displayUnits => SetCustomDisplayUnit(displayUnits, customUnit), showLabel, null, IsBottomAxis);
        }

        /// <summary>
        ///     Sets custom display units for the scatter chart X-axis with custom label text.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal PowerPointChart SetScatterXAxisDisplayUnits(double customUnit, string labelText, bool showLabel = true) {
            if (!IsFinite(customUnit) || customUnit <= 0) {
                throw new ArgumentOutOfRangeException(nameof(customUnit));
            }
            ArgumentException.ThrowIfNullOrWhiteSpace(labelText);
            if (!CanResolveScatterAxis(ResolveScatterXAxis)) {
                return this;
            }

            return SetValueAxisDisplayUnitsCore(displayUnits => SetCustomDisplayUnit(displayUnits, customUnit), showLabel, labelText, IsBottomAxis);
        }

        /// <summary>
        ///     Clears display units from the scatter chart X-axis.
        /// </summary>
        public PowerPointChart ClearScatterXAxisDisplayUnits() {
            if (!CanResolveScatterAxis(ResolveScatterXAxis)) {
                return this;
            }

            return ClearValueAxisDisplayUnits(IsBottomAxis);
        }

        /// <summary>
        ///     Sets display units for the scatter chart Y-axis.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal PowerPointChart SetScatterYAxisDisplayUnits(OfficeChartDisplayUnit unit, bool showLabel = true) {
            if (!CanResolveScatterAxis(ResolveScatterYAxis)) {
                return this;
            }

            return SetValueAxisDisplayUnitsCore(displayUnits => SetBuiltInDisplayUnit(displayUnits, unit), showLabel, null, IsLeftAxis);
        }

        /// <summary>
        ///     Sets display units for the scatter chart Y-axis with custom label text.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal PowerPointChart SetScatterYAxisDisplayUnits(OfficeChartDisplayUnit unit, string labelText, bool showLabel = true) {
            ArgumentException.ThrowIfNullOrWhiteSpace(labelText);
            if (!CanResolveScatterAxis(ResolveScatterYAxis)) {
                return this;
            }

            return SetValueAxisDisplayUnitsCore(displayUnits => SetBuiltInDisplayUnit(displayUnits, unit), showLabel, labelText, IsLeftAxis);
        }

        /// <summary>
        ///     Sets custom display units for the scatter chart Y-axis.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal PowerPointChart SetScatterYAxisDisplayUnits(double customUnit, bool showLabel = true) {
            if (!IsFinite(customUnit) || customUnit <= 0) {
                throw new ArgumentOutOfRangeException(nameof(customUnit));
            }
            if (!CanResolveScatterAxis(ResolveScatterYAxis)) {
                return this;
            }

            return SetValueAxisDisplayUnitsCore(displayUnits => SetCustomDisplayUnit(displayUnits, customUnit), showLabel, null, IsLeftAxis);
        }

        /// <summary>
        ///     Sets custom display units for the scatter chart Y-axis with custom label text.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal PowerPointChart SetScatterYAxisDisplayUnits(double customUnit, string labelText, bool showLabel = true) {
            if (!IsFinite(customUnit) || customUnit <= 0) {
                throw new ArgumentOutOfRangeException(nameof(customUnit));
            }
            ArgumentException.ThrowIfNullOrWhiteSpace(labelText);
            if (!CanResolveScatterAxis(ResolveScatterYAxis)) {
                return this;
            }

            return SetValueAxisDisplayUnitsCore(displayUnits => SetCustomDisplayUnit(displayUnits, customUnit), showLabel, labelText, IsLeftAxis);
        }

        /// <summary>
        ///     Clears display units from the scatter chart Y-axis.
        /// </summary>
        public PowerPointChart ClearScatterYAxisDisplayUnits() {
            if (!CanResolveScatterAxis(ResolveScatterYAxis)) {
                return this;
            }

            return ClearValueAxisDisplayUnits(IsLeftAxis);
        }

        /// <summary>
        ///     Sets display units for the value axis.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal PowerPointChart SetValueAxisDisplayUnits(OfficeChartDisplayUnit unit, bool showLabel = true, OfficeChartAxisGroup axisGroup = OfficeChartAxisGroup.Primary) {
            return SetValueAxisDisplayUnitsCore(displayUnits => SetBuiltInDisplayUnit(displayUnits, unit), showLabel, predicate: AxisInGroup(ValueAxisName, axisGroup));
        }

        /// <summary>
        ///     Sets display units for the value axis with custom label text.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal PowerPointChart SetValueAxisDisplayUnits(OfficeChartDisplayUnit unit, string labelText, bool showLabel = true, OfficeChartAxisGroup axisGroup = OfficeChartAxisGroup.Primary) {
            ArgumentException.ThrowIfNullOrWhiteSpace(labelText);

            return SetValueAxisDisplayUnitsCore(displayUnits => SetBuiltInDisplayUnit(displayUnits, unit), showLabel, labelText, predicate: AxisInGroup(ValueAxisName, axisGroup));
        }

        /// <summary>
        ///     Sets custom display units for the value axis.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal PowerPointChart SetValueAxisDisplayUnits(double customUnit, bool showLabel = true, OfficeChartAxisGroup axisGroup = OfficeChartAxisGroup.Primary) {
            if (!IsFinite(customUnit) || customUnit <= 0) {
                throw new ArgumentOutOfRangeException(nameof(customUnit));
            }

            return SetValueAxisDisplayUnitsCore(displayUnits => SetCustomDisplayUnit(displayUnits, customUnit), showLabel, predicate: AxisInGroup(ValueAxisName, axisGroup));
        }

        /// <summary>
        ///     Sets custom display units for the value axis with custom label text.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal PowerPointChart SetValueAxisDisplayUnits(double customUnit, string labelText, bool showLabel = true, OfficeChartAxisGroup axisGroup = OfficeChartAxisGroup.Primary) {
            if (!IsFinite(customUnit) || customUnit <= 0) {
                throw new ArgumentOutOfRangeException(nameof(customUnit));
            }
            ArgumentException.ThrowIfNullOrWhiteSpace(labelText);

            return SetValueAxisDisplayUnitsCore(displayUnits => SetCustomDisplayUnit(displayUnits, customUnit), showLabel, labelText, predicate: AxisInGroup(ValueAxisName, axisGroup));
        }

        /// <summary>
        ///     Clears display units from the value axis.
        /// </summary>
        public PowerPointChart ClearValueAxisDisplayUnits(OfficeChartAxisGroup axisGroup = OfficeChartAxisGroup.Primary) {
            return ClearValueAxisDisplayUnits(AxisInGroup(ValueAxisName, axisGroup));
        }
    }
}
