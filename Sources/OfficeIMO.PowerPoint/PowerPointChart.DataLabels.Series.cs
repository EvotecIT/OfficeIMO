using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint {
        //     Represents a chart on a slide.
        public partial class PowerPointChart : PowerPointShape {
        /// <summary>
        ///     Configures data labels for a single series by index.
        /// </summary>
#pragma warning disable RS0026 // Overloads differ by required parameters; optional ones stay last.
        public PowerPointChart SetSeriesDataLabels(int seriesIndex, bool showValue = true, bool showCategoryName = false,
#pragma warning restore RS0026
            bool showSeriesName = false, bool showLegendKey = false, bool showPercent = false,
            OfficeChartDataLabelPosition? position = null, string? numberFormat = null, bool sourceLinked = false) {
            ArgumentOutOfRangeException.ThrowIfNegative(seriesIndex);
            if (numberFormat != null && string.IsNullOrWhiteSpace(numberFormat)) {
                throw new ArgumentException("Number format cannot be empty.", nameof(numberFormat));
            }

            bool applied = ApplySeriesByIndex(seriesIndex, series => {
                ApplyDataLabelOverrides(EnsureDataLabels(series), showLegendKey, showValue, showCategoryName, showSeriesName,
                    showPercent, position, numberFormat, sourceLinked);
            });

            if (!applied) {
                throw new InvalidOperationException($"Series index {seriesIndex} was not found.");
            }

            MarkChartEdited();
            return this;
        }

        /// <summary>
        ///     Configures data labels for a single series by name.
        /// </summary>
#pragma warning disable RS0026 // Overloads differ by required parameters; optional ones stay last.
        public PowerPointChart SetSeriesDataLabels(string seriesName, bool showValue = true, bool showCategoryName = false,
#pragma warning restore RS0026
            bool showSeriesName = false, bool showLegendKey = false, bool showPercent = false,
            OfficeChartDataLabelPosition? position = null, string? numberFormat = null, bool sourceLinked = false,
            bool ignoreCase = true) {
            ArgumentNullException.ThrowIfNull(seriesName);
            if (numberFormat != null && string.IsNullOrWhiteSpace(numberFormat)) {
                throw new ArgumentException("Number format cannot be empty.", nameof(numberFormat));
            }

            bool applied = ApplySeriesByName(seriesName, ignoreCase, series => {
                ApplyDataLabelOverrides(EnsureDataLabels(series), showLegendKey, showValue, showCategoryName, showSeriesName,
                    showPercent, position, numberFormat, sourceLinked);
            });

            if (!applied) {
                throw new InvalidOperationException($"Series '{seriesName}' was not found.");
            }

            MarkChartEdited();
            return this;
        }

        /// <summary>
        ///     Enables callout-style labels for a series by index.
        /// </summary>
#pragma warning disable RS0026 // Existing overload family; only the color type or font-family parameter names changed.
        public PowerPointChart SetSeriesDataLabelCallouts(int seriesIndex, bool enabled = true,
            OfficeChartDataLabelPosition? position = null, OfficeColor? lineColor = null, OfficeLength? lineWidth = null) {
#pragma warning restore RS0026
            ArgumentOutOfRangeException.ThrowIfNegative(seriesIndex);

            OfficeChartDataLabelPosition? resolvedPosition = enabled ? position ?? OfficeChartDataLabelPosition.OutsideEnd : position;
            SetSeriesDataLabels(seriesIndex, showValue: enabled, showCategoryName: false, showSeriesName: false,
                showLegendKey: false, showPercent: false, position: resolvedPosition, numberFormat: null, sourceLinked: false);
            SetSeriesDataLabelLeaderLines(seriesIndex, enabled, lineColor, lineWidth);
            ApplySeriesByIndex(seriesIndex, series => OfficeOpenXmlChartDataLabels.ApplyCallout(EnsureDataLabels(series), enabled, lineColor, lineWidth));
            return this;
        }

        /// <summary>
        ///     Enables callout-style labels for a series by name.
        /// </summary>
#pragma warning disable RS0026 // Existing overload family; only the color type or font-family parameter names changed.
        public PowerPointChart SetSeriesDataLabelCallouts(string seriesName, bool enabled = true,
            OfficeChartDataLabelPosition? position = null, OfficeColor? lineColor = null, OfficeLength? lineWidth = null,
            bool ignoreCase = true) {
#pragma warning restore RS0026
            ArgumentNullException.ThrowIfNull(seriesName);

            OfficeChartDataLabelPosition? resolvedPosition = enabled ? position ?? OfficeChartDataLabelPosition.OutsideEnd : position;
            SetSeriesDataLabels(seriesName, showValue: enabled, showCategoryName: false, showSeriesName: false,
                showLegendKey: false, showPercent: false, position: resolvedPosition, numberFormat: null, sourceLinked: false,
                ignoreCase: ignoreCase);
            SetSeriesDataLabelLeaderLines(seriesName, enabled, lineColor, lineWidth, ignoreCase);
            ApplySeriesByName(seriesName, ignoreCase, series => OfficeOpenXmlChartDataLabels.ApplyCallout(EnsureDataLabels(series), enabled, lineColor, lineWidth));
            return this;
        }

        /// <summary>
        ///     Sets data label text style for a series by index.
        /// </summary>
#pragma warning disable RS0026 // Existing overload family; only the color type or font-family parameter names changed.
        public PowerPointChart SetSeriesDataLabelTextStyle(int seriesIndex, OfficeLength? fontSize = null, bool? bold = null,
            bool? italic = null, OfficeColor? color = null, string? fontFamily = null) {
#pragma warning restore RS0026
            ArgumentOutOfRangeException.ThrowIfNegative(seriesIndex);
            ValidateTextStyle(fontSize, color, fontFamily);

            bool applied = ApplySeriesByIndex(seriesIndex, series => {
                ApplyDataLabelTextStyle(EnsureDataLabels(series), fontSize, bold, italic, color, fontFamily);
            });

            if (!applied) {
                throw new InvalidOperationException($"Series index {seriesIndex} was not found.");
            }

            MarkChartEdited();
            return this;
        }

        /// <summary>
        ///     Sets data label text style for a series by name.
        /// </summary>
#pragma warning disable RS0026 // Existing overload family; only the color type or font-family parameter names changed.
        public PowerPointChart SetSeriesDataLabelTextStyle(string seriesName, OfficeLength? fontSize = null, bool? bold = null,
            bool? italic = null, OfficeColor? color = null, string? fontFamily = null, bool ignoreCase = true) {
#pragma warning restore RS0026
            ArgumentNullException.ThrowIfNull(seriesName);
            ValidateTextStyle(fontSize, color, fontFamily);

            bool applied = ApplySeriesByName(seriesName, ignoreCase, series => {
                ApplyDataLabelTextStyle(EnsureDataLabels(series), fontSize, bold, italic, color, fontFamily);
            });

            if (!applied) {
                throw new InvalidOperationException($"Series '{seriesName}' was not found.");
            }

            MarkChartEdited();
            return this;
        }

        /// <summary>
        ///     Sets data label shape styling for a series by index.
        /// </summary>
#pragma warning disable RS0026 // Existing overload family; only the color type or font-family parameter names changed.
        public PowerPointChart SetSeriesDataLabelShapeStyle(int seriesIndex, OfficeColor? fillColor = null, OfficeColor? lineColor = null,
            OfficeLength? lineWidth = null, bool noFill = false, bool noLine = false) {
#pragma warning restore RS0026
            ArgumentOutOfRangeException.ThrowIfNegative(seriesIndex);
            ValidateAreaStyle(fillColor, lineColor, lineWidth, noFill, noLine);

            bool applied = ApplySeriesByIndex(seriesIndex, series => {
                ApplyDataLabelShapeStyle(EnsureDataLabels(series), fillColor, lineColor, lineWidth, noFill, noLine);
            });

            if (!applied) {
                throw new InvalidOperationException($"Series index {seriesIndex} was not found.");
            }

            MarkChartEdited();
            return this;
        }

        /// <summary>
        ///     Sets data label shape styling for a series by name.
        /// </summary>
#pragma warning disable RS0026 // Existing overload family; only the color type or font-family parameter names changed.
        public PowerPointChart SetSeriesDataLabelShapeStyle(string seriesName, OfficeColor? fillColor = null, OfficeColor? lineColor = null,
            OfficeLength? lineWidth = null, bool noFill = false, bool noLine = false, bool ignoreCase = true) {
#pragma warning restore RS0026
            ArgumentNullException.ThrowIfNull(seriesName);
            ValidateAreaStyle(fillColor, lineColor, lineWidth, noFill, noLine);

            bool applied = ApplySeriesByName(seriesName, ignoreCase, series => {
                ApplyDataLabelShapeStyle(EnsureDataLabels(series), fillColor, lineColor, lineWidth, noFill, noLine);
            });

            if (!applied) {
                throw new InvalidOperationException($"Series '{seriesName}' was not found.");
            }

            MarkChartEdited();
            return this;
        }

        /// <summary>
        ///     Configures data label leader lines for a series by index.
        /// </summary>
#pragma warning disable RS0026 // Existing overload family; only the color type or font-family parameter names changed.
        public PowerPointChart SetSeriesDataLabelLeaderLines(int seriesIndex, bool showLeaderLines = true, OfficeColor? lineColor = null,
            OfficeLength? lineWidth = null) {
#pragma warning restore RS0026
            ArgumentOutOfRangeException.ThrowIfNegative(seriesIndex);
            ValidateDataLabelLeaderLines(lineColor, lineWidth);

            bool applied = ApplySeriesByIndex(seriesIndex, series => {
                ApplyDataLabelLeaderLines(EnsureDataLabels(series), showLeaderLines, lineColor, lineWidth);
            });

            if (!applied) {
                throw new InvalidOperationException($"Series index {seriesIndex} was not found.");
            }

            MarkChartEdited();
            return this;
        }

        /// <summary>
        ///     Configures data label leader lines for a series by name.
        /// </summary>
#pragma warning disable RS0026 // Existing overload family; only the color type or font-family parameter names changed.
        public PowerPointChart SetSeriesDataLabelLeaderLines(string seriesName, bool showLeaderLines = true, OfficeColor? lineColor = null,
            OfficeLength? lineWidth = null, bool ignoreCase = true) {
#pragma warning restore RS0026
            ArgumentNullException.ThrowIfNull(seriesName);
            ValidateDataLabelLeaderLines(lineColor, lineWidth);

            bool applied = ApplySeriesByName(seriesName, ignoreCase, series => {
                ApplyDataLabelLeaderLines(EnsureDataLabels(series), showLeaderLines, lineColor, lineWidth);
            });

            if (!applied) {
                throw new InvalidOperationException($"Series '{seriesName}' was not found.");
            }

            MarkChartEdited();
            return this;
        }

        /// <summary>
        ///     Sets the data label separator for a series by index.
        /// </summary>
        public PowerPointChart SetSeriesDataLabelSeparator(int seriesIndex, string? separator) {
            ArgumentOutOfRangeException.ThrowIfNegative(seriesIndex);
            if (separator != null && string.IsNullOrWhiteSpace(separator)) {
                throw new ArgumentException("Separator cannot be empty.", nameof(separator));
            }

            bool applied = ApplySeriesByIndex(seriesIndex, series => {
                ApplyDataLabelSeparator(EnsureDataLabels(series), separator);
            });

            if (!applied) {
                throw new InvalidOperationException($"Series index {seriesIndex} was not found.");
            }

            MarkChartEdited();
            return this;
        }

        /// <summary>
        ///     Sets the data label separator for a series by name.
        /// </summary>
        public PowerPointChart SetSeriesDataLabelSeparator(string seriesName, string? separator, bool ignoreCase = true) {
            ArgumentNullException.ThrowIfNull(seriesName);
            if (separator != null && string.IsNullOrWhiteSpace(separator)) {
                throw new ArgumentException("Separator cannot be empty.", nameof(separator));
            }

            bool applied = ApplySeriesByName(seriesName, ignoreCase, series => {
                ApplyDataLabelSeparator(EnsureDataLabels(series), separator);
            });

            if (!applied) {
                throw new InvalidOperationException($"Series '{seriesName}' was not found.");
            }

            MarkChartEdited();
            return this;
        }

        /// <summary>
        ///     Applies a reusable data label template to a series by index.
        /// </summary>
        public PowerPointChart SetSeriesDataLabelTemplate(int seriesIndex, OfficeChartDataLabelTemplate template) {
            ArgumentOutOfRangeException.ThrowIfNegative(seriesIndex);
            ArgumentNullException.ThrowIfNull(template);

            bool applied = ApplySeriesByIndex(seriesIndex, series => {
                ApplyDataLabelTemplate(series, template);
            });

            if (!applied) {
                throw new InvalidOperationException($"Series index {seriesIndex} was not found.");
            }

            MarkChartEdited();
            return this;
        }

        /// <summary>
        ///     Applies a reusable data label template to a series by name.
        /// </summary>
        public PowerPointChart SetSeriesDataLabelTemplate(string seriesName, OfficeChartDataLabelTemplate template,
            bool ignoreCase = true) {
            ArgumentNullException.ThrowIfNull(seriesName);
            ArgumentNullException.ThrowIfNull(template);

            bool applied = ApplySeriesByName(seriesName, ignoreCase, series => {
                ApplyDataLabelTemplate(series, template);
            });

            if (!applied) {
                throw new InvalidOperationException($"Series '{seriesName}' was not found.");
            }

            MarkChartEdited();
            return this;
        }

        /// <summary>
        ///     Removes series-level data label settings by series index.
        /// </summary>
        public PowerPointChart ClearSeriesDataLabels(int seriesIndex) {
            ArgumentOutOfRangeException.ThrowIfNegative(seriesIndex);

            bool applied = ApplySeriesByIndex(seriesIndex, RemoveDataLabels);

            if (!applied) {
                throw new InvalidOperationException($"Series index {seriesIndex} was not found.");
            }

            MarkChartEdited();
            return this;
        }

        /// <summary>
        ///     Removes series-level data label settings by series name.
        /// </summary>
        public PowerPointChart ClearSeriesDataLabels(string seriesName, bool ignoreCase = true) {
            ArgumentNullException.ThrowIfNull(seriesName);

            bool applied = ApplySeriesByName(seriesName, ignoreCase, RemoveDataLabels);

            if (!applied) {
                throw new InvalidOperationException($"Series '{seriesName}' was not found.");
            }

            MarkChartEdited();
            return this;
        }
    }
}
