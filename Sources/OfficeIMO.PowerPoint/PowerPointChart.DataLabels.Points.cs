using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint {
        //     Represents a chart on a slide.
        public partial class PowerPointChart : PowerPointShape {
        /// <summary>
        ///     Applies a reusable data label template to a specific point by series index.
        /// </summary>
        public PowerPointChart SetSeriesDataLabelTemplateForPoint(int seriesIndex, int pointIndex,
            OfficeChartDataLabelTemplate template) {
            ArgumentOutOfRangeException.ThrowIfNegative(seriesIndex);
            ArgumentOutOfRangeException.ThrowIfNegative(pointIndex);
            ArgumentNullException.ThrowIfNull(template);

            bool applied = ApplySeriesByIndex(seriesIndex, series => {
                ApplySeriesLeaderLineTemplate(series, template);
                ApplyPointDataLabelTemplate(EnsureDataLabel(series, pointIndex), template);
            });

            if (!applied) {
                throw new InvalidOperationException($"Series index {seriesIndex} was not found.");
            }

            MarkChartEdited();
            return this;
        }

        /// <summary>
        ///     Applies a reusable data label template to a specific point by series name.
        /// </summary>
        public PowerPointChart SetSeriesDataLabelTemplateForPoint(string seriesName, int pointIndex,
            OfficeChartDataLabelTemplate template, bool ignoreCase = true) {
            ArgumentNullException.ThrowIfNull(seriesName);
            ArgumentOutOfRangeException.ThrowIfNegative(pointIndex);
            ArgumentNullException.ThrowIfNull(template);

            bool applied = ApplySeriesByName(seriesName, ignoreCase, series => {
                ApplySeriesLeaderLineTemplate(series, template);
                ApplyPointDataLabelTemplate(EnsureDataLabel(series, pointIndex), template);
            });

            if (!applied) {
                throw new InvalidOperationException($"Series '{seriesName}' was not found.");
            }

            MarkChartEdited();
            return this;
        }

        /// <summary>
        ///     Removes point-level data label overrides for a specific point by series index.
        /// </summary>
        public PowerPointChart ClearSeriesDataLabelForPoint(int seriesIndex, int pointIndex) {
            ArgumentOutOfRangeException.ThrowIfNegative(seriesIndex);
            ArgumentOutOfRangeException.ThrowIfNegative(pointIndex);

            bool applied = ApplySeriesByIndex(seriesIndex, series => {
                ClearDataLabel(series, pointIndex);
            });

            if (!applied) {
                throw new InvalidOperationException($"Series index {seriesIndex} was not found.");
            }

            MarkChartEdited();
            return this;
        }

        /// <summary>
        ///     Removes point-level data label overrides for a specific point by series name.
        /// </summary>
        public PowerPointChart ClearSeriesDataLabelForPoint(string seriesName, int pointIndex, bool ignoreCase = true) {
            ArgumentNullException.ThrowIfNull(seriesName);
            ArgumentOutOfRangeException.ThrowIfNegative(pointIndex);

            bool applied = ApplySeriesByName(seriesName, ignoreCase, series => {
                ClearDataLabel(series, pointIndex);
            });

            if (!applied) {
                throw new InvalidOperationException($"Series '{seriesName}' was not found.");
            }

            MarkChartEdited();
            return this;
        }

        /// <summary>
        ///     Configures a single data label point by series index and point index.
        /// </summary>
#pragma warning disable RS0026 // Overloads differ by required parameters; optional ones stay last.
        public PowerPointChart SetSeriesDataLabelForPoint(int seriesIndex, int pointIndex, bool? showValue = null,
#pragma warning restore RS0026
            bool? showCategoryName = null, bool? showSeriesName = null, bool? showLegendKey = null,
            bool? showPercent = null, OfficeChartDataLabelPosition? position = null, string? numberFormat = null,
            bool sourceLinked = false) {
            ArgumentOutOfRangeException.ThrowIfNegative(seriesIndex);
            ArgumentOutOfRangeException.ThrowIfNegative(pointIndex);
            if (numberFormat != null && string.IsNullOrWhiteSpace(numberFormat)) {
                throw new ArgumentException("Number format cannot be empty.", nameof(numberFormat));
            }

            bool applied = ApplySeriesByIndex(seriesIndex, series => {
                OfficeXmlNode label = EnsureDataLabel(series, pointIndex);
                ApplyDataLabelOverrides(label, showLegendKey, showValue, showCategoryName, showSeriesName, showPercent,
                    position, numberFormat, sourceLinked);
            });

            if (!applied) {
                throw new InvalidOperationException($"Series index {seriesIndex} was not found.");
            }

            MarkChartEdited();
            return this;
        }

        /// <summary>
        ///     Configures a single data label point by series name and point index.
        /// </summary>
#pragma warning disable RS0026 // Overloads differ by required parameters; optional ones stay last.
        public PowerPointChart SetSeriesDataLabelForPoint(string seriesName, int pointIndex, bool? showValue = null,
#pragma warning restore RS0026
            bool? showCategoryName = null, bool? showSeriesName = null, bool? showLegendKey = null,
            bool? showPercent = null, OfficeChartDataLabelPosition? position = null, string? numberFormat = null,
            bool sourceLinked = false, bool ignoreCase = true) {
            ArgumentNullException.ThrowIfNull(seriesName);
            ArgumentOutOfRangeException.ThrowIfNegative(pointIndex);
            if (numberFormat != null && string.IsNullOrWhiteSpace(numberFormat)) {
                throw new ArgumentException("Number format cannot be empty.", nameof(numberFormat));
            }

            bool applied = ApplySeriesByName(seriesName, ignoreCase, series => {
                OfficeXmlNode label = EnsureDataLabel(series, pointIndex);
                ApplyDataLabelOverrides(label, showLegendKey, showValue, showCategoryName, showSeriesName, showPercent,
                    position, numberFormat, sourceLinked);
            });

            if (!applied) {
                throw new InvalidOperationException($"Series '{seriesName}' was not found.");
            }

            MarkChartEdited();
            return this;
        }

        /// <summary>
        ///     Sets data label text style for a specific point by series index.
        /// </summary>
#pragma warning disable RS0026 // Existing overload family; only the color type or font-family parameter names changed.
        public PowerPointChart SetSeriesDataLabelTextStyleForPoint(int seriesIndex, int pointIndex,
            OfficeLength? fontSize = null, bool? bold = null, bool? italic = null,
            OfficeColor? color = null, string? fontFamily = null) {
#pragma warning restore RS0026
            ArgumentOutOfRangeException.ThrowIfNegative(seriesIndex);
            ArgumentOutOfRangeException.ThrowIfNegative(pointIndex);
            ValidateTextStyle(fontSize, color, fontFamily);

            bool applied = ApplySeriesByIndex(seriesIndex, series => {
                OfficeXmlNode label = EnsureDataLabel(series, pointIndex);
                ApplyDataLabelTextStyle(label, fontSize, bold, italic, color, fontFamily);
            });

            if (!applied) {
                throw new InvalidOperationException($"Series index {seriesIndex} was not found.");
            }

            MarkChartEdited();
            return this;
        }

        /// <summary>
        ///     Sets data label text style for a specific point by series name.
        /// </summary>
#pragma warning disable RS0026 // Existing overload family; only the color type or font-family parameter names changed.
        public PowerPointChart SetSeriesDataLabelTextStyleForPoint(string seriesName, int pointIndex,
            OfficeLength? fontSize = null, bool? bold = null, bool? italic = null,
            OfficeColor? color = null, string? fontFamily = null, bool ignoreCase = true) {
#pragma warning restore RS0026
            ArgumentNullException.ThrowIfNull(seriesName);
            ArgumentOutOfRangeException.ThrowIfNegative(pointIndex);
            ValidateTextStyle(fontSize, color, fontFamily);

            bool applied = ApplySeriesByName(seriesName, ignoreCase, series => {
                OfficeXmlNode label = EnsureDataLabel(series, pointIndex);
                ApplyDataLabelTextStyle(label, fontSize, bold, italic, color, fontFamily);
            });

            if (!applied) {
                throw new InvalidOperationException($"Series '{seriesName}' was not found.");
            }

            MarkChartEdited();
            return this;
        }

        /// <summary>
        ///     Sets data label shape styling for a specific point by series index.
        /// </summary>
#pragma warning disable RS0026 // Existing overload family; only the color type or font-family parameter names changed.
        public PowerPointChart SetSeriesDataLabelShapeStyleForPoint(int seriesIndex, int pointIndex,
            OfficeColor? fillColor = null, OfficeColor? lineColor = null, OfficeLength? lineWidth = null,
            bool noFill = false, bool noLine = false) {
#pragma warning restore RS0026
            ArgumentOutOfRangeException.ThrowIfNegative(seriesIndex);
            ArgumentOutOfRangeException.ThrowIfNegative(pointIndex);
            ValidateAreaStyle(fillColor, lineColor, lineWidth, noFill, noLine);

            bool applied = ApplySeriesByIndex(seriesIndex, series => {
                OfficeXmlNode label = EnsureDataLabel(series, pointIndex);
                ApplyDataLabelShapeStyle(label, fillColor, lineColor, lineWidth, noFill, noLine);
            });

            if (!applied) {
                throw new InvalidOperationException($"Series index {seriesIndex} was not found.");
            }

            MarkChartEdited();
            return this;
        }

        /// <summary>
        ///     Sets data label shape styling for a specific point by series name.
        /// </summary>
#pragma warning disable RS0026 // Existing overload family; only the color type or font-family parameter names changed.
        public PowerPointChart SetSeriesDataLabelShapeStyleForPoint(string seriesName, int pointIndex,
            OfficeColor? fillColor = null, OfficeColor? lineColor = null, OfficeLength? lineWidth = null,
            bool noFill = false, bool noLine = false, bool ignoreCase = true) {
#pragma warning restore RS0026
            ArgumentNullException.ThrowIfNull(seriesName);
            ArgumentOutOfRangeException.ThrowIfNegative(pointIndex);
            ValidateAreaStyle(fillColor, lineColor, lineWidth, noFill, noLine);

            bool applied = ApplySeriesByName(seriesName, ignoreCase, series => {
                OfficeXmlNode label = EnsureDataLabel(series, pointIndex);
                ApplyDataLabelShapeStyle(label, fillColor, lineColor, lineWidth, noFill, noLine);
            });

            if (!applied) {
                throw new InvalidOperationException($"Series '{seriesName}' was not found.");
            }

            MarkChartEdited();
            return this;
        }

        /// <summary>
        ///     Enables callout-style labels for a specific point by series index.
        /// </summary>
#pragma warning disable RS0026 // Overloads differ by required parameters; optional ones stay last.
        public PowerPointChart SetSeriesDataLabelCalloutsForPoint(int seriesIndex, int pointIndex, bool enabled = true,
#pragma warning restore RS0026
            OfficeChartDataLabelPosition? position = null) {
            ArgumentOutOfRangeException.ThrowIfNegative(seriesIndex);
            ArgumentOutOfRangeException.ThrowIfNegative(pointIndex);

            OfficeChartDataLabelPosition? resolvedPosition = enabled ? position ?? OfficeChartDataLabelPosition.OutsideEnd : position;
            bool applied = ApplySeriesByIndex(seriesIndex, series => {
                OfficeXmlNode label = EnsureDataLabel(series, pointIndex);
                ApplyDataLabelOverrides(label, showLegendKey: false, showValue: enabled, showCategoryName: false,
                    showSeriesName: false, showPercent: false, position: resolvedPosition, numberFormat: null,
                    sourceLinked: false);
                ApplyDataLabelLeaderLines(EnsureDataLabels(series), enabled, lineColor: null, lineWidth: null);
                OfficeOpenXmlChartDataLabels.ApplyCallout(label, enabled, lineColor: null, lineWidth: null);
            });

            if (!applied) {
                throw new InvalidOperationException($"Series index {seriesIndex} was not found.");
            }

            MarkChartEdited();
            return this;
        }

        /// <summary>
        ///     Enables callout-style labels for a specific point by series name.
        /// </summary>
#pragma warning disable RS0026 // Overloads differ by required parameters; optional ones stay last.
        public PowerPointChart SetSeriesDataLabelCalloutsForPoint(string seriesName, int pointIndex, bool enabled = true,
#pragma warning restore RS0026
            OfficeChartDataLabelPosition? position = null,
            bool ignoreCase = true) {
            ArgumentNullException.ThrowIfNull(seriesName);
            ArgumentOutOfRangeException.ThrowIfNegative(pointIndex);

            OfficeChartDataLabelPosition? resolvedPosition = enabled ? position ?? OfficeChartDataLabelPosition.OutsideEnd : position;
            bool applied = ApplySeriesByName(seriesName, ignoreCase, series => {
                OfficeXmlNode label = EnsureDataLabel(series, pointIndex);
                ApplyDataLabelOverrides(label, showLegendKey: false, showValue: enabled, showCategoryName: false,
                    showSeriesName: false, showPercent: false, position: resolvedPosition, numberFormat: null,
                    sourceLinked: false);
                ApplyDataLabelLeaderLines(EnsureDataLabels(series), enabled, lineColor: null, lineWidth: null);
                OfficeOpenXmlChartDataLabels.ApplyCallout(label, enabled, lineColor: null, lineWidth: null);
            });

            if (!applied) {
                throw new InvalidOperationException($"Series '{seriesName}' was not found.");
            }

            MarkChartEdited();
            return this;
        }

        /// <summary>
        ///     Sets the data label separator for a specific point by series index.
        /// </summary>
        public PowerPointChart SetSeriesDataLabelSeparatorForPoint(int seriesIndex, int pointIndex, string? separator) {
            ArgumentOutOfRangeException.ThrowIfNegative(seriesIndex);
            ArgumentOutOfRangeException.ThrowIfNegative(pointIndex);
            if (separator != null && string.IsNullOrWhiteSpace(separator)) {
                throw new ArgumentException("Separator cannot be empty.", nameof(separator));
            }

            bool applied = ApplySeriesByIndex(seriesIndex, series => {
                OfficeXmlNode label = EnsureDataLabel(series, pointIndex);
                ApplyDataLabelSeparator(label, separator);
            });

            if (!applied) {
                throw new InvalidOperationException($"Series index {seriesIndex} was not found.");
            }

            MarkChartEdited();
            return this;
        }

        /// <summary>
        ///     Sets the data label separator for a specific point by series name.
        /// </summary>
        public PowerPointChart SetSeriesDataLabelSeparatorForPoint(string seriesName, int pointIndex, string? separator,
            bool ignoreCase = true) {
            ArgumentNullException.ThrowIfNull(seriesName);
            ArgumentOutOfRangeException.ThrowIfNegative(pointIndex);
            if (separator != null && string.IsNullOrWhiteSpace(separator)) {
                throw new ArgumentException("Separator cannot be empty.", nameof(separator));
            }

            bool applied = ApplySeriesByName(seriesName, ignoreCase, series => {
                OfficeXmlNode label = EnsureDataLabel(series, pointIndex);
                ApplyDataLabelSeparator(label, separator);
            });

            if (!applied) {
                throw new InvalidOperationException($"Series '{seriesName}' was not found.");
            }

            MarkChartEdited();
            return this;
        }
    }
}
