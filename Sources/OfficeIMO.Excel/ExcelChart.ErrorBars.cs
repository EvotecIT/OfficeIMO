#pragma warning disable RS0026 // The required int or string series key keeps the index and name overloads unambiguous, as for trendlines.
using OfficeIMO.Drawing;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.Excel.OpenXml.ExcelChartXml;

namespace OfficeIMO.Excel {
    // Series error bars: authoring, removal and the typed read shared with the image export.
    public sealed partial class ExcelChart {
        // Elements that follow c:errBars in a series, in the order the insertion point is looked up.
        private static readonly string[] SeriesChildrenAfterErrorBars = {
            "cat", "val", "xVal", "yVal", "bubbleSize", "shape", "smooth", "bubble3D", "extLst"
        };

        /// <summary>
        /// Adds or replaces the error bars of a chart series by index, or removes all of its error bars when
        /// <paramref name="errorBars"/> is <see langword="null"/>.
        /// </summary>
        /// <param name="seriesIndex">Zero-based series index.</param>
        /// <param name="errorBars">The error bars to set; null removes the series' error bars.</param>
        /// <remarks>
        /// Bar, line, area, scatter and bubble series take error bars. A series keeps one set per direction, so setting
        /// the same direction again replaces it. Custom ranges without a sheet name refer to the chart's worksheet; for a
        /// chart sheet, to the worksheet its data ranges use, or the first visible worksheet when the chart holds its own data.
        /// </remarks>
        public ExcelChart SetSeriesErrorBars(int seriesIndex, OfficeChartErrorBars? errorBars) {
            ArgumentOutOfRangeException.ThrowIfNegative(seriesIndex);
            ErrorBarSources? sources = errorBars == null ? null : PrepareErrorBars(errorBars);
            bool applied = ApplySeriesByIndex(seriesIndex, series => ApplyOrRemoveErrorBars(series, errorBars, sources));
            if (!applied) throw new InvalidOperationException($"Series index {seriesIndex} was not found.");
            Save();
            return this;
        }

        /// <summary>
        /// Adds or replaces the error bars of a chart series by name, or removes all of its error bars when
        /// <paramref name="errorBars"/> is <see langword="null"/>.
        /// </summary>
        /// <param name="seriesName">Series name.</param>
        /// <param name="errorBars">The error bars to set; null removes the series' error bars.</param>
        /// <param name="ignoreCase">Whether the series name is matched without regard to case.</param>
        /// <remarks>See <see cref="SetSeriesErrorBars(int, OfficeChartErrorBars?)"/>.</remarks>
        public ExcelChart SetSeriesErrorBars(string seriesName, OfficeChartErrorBars? errorBars, bool ignoreCase = true) {
            ArgumentNullException.ThrowIfNull(seriesName);
            ErrorBarSources? sources = errorBars == null ? null : PrepareErrorBars(errorBars);
            bool applied = ApplySeriesByName(seriesName, ignoreCase, series => ApplyOrRemoveErrorBars(series, errorBars, sources));
            if (!applied) throw new InvalidOperationException($"Series '{seriesName}' was not found.");
            Save();
            return this;
        }

        private static void ApplyOrRemoveErrorBars(OfficeXmlNode series, OfficeChartErrorBars? errorBars, ErrorBarSources? sources) {
            if (errorBars == null) RemoveErrorBars(series, null);
            else ApplyErrorBars(series, errorBars.ValueType, errorBars.Value, errorBars.Type, errorBars.Direction, sources!,
                errorBars.EndCap, errorBars.Color, errorBars.Width);
        }

        /// <summary>Reads the error bars of a chart series by index, as the chart stores them; empty when it has none.</summary>
        public IReadOnlyList<OfficeChartErrorBars> GetSeriesErrorBars(int seriesIndex) {
            ArgumentOutOfRangeException.ThrowIfNegative(seriesIndex);
            IReadOnlyList<OfficeChartErrorBars>? result = null;
            bool found = ApplySeriesByIndex(seriesIndex, series => result = ReadStoredErrorBars(series));
            if (!found) throw new InvalidOperationException($"Series index {seriesIndex} was not found.");
            return result ?? Array.Empty<OfficeChartErrorBars>();
        }

        /// <summary>Reads the error bars of a chart series by name, as the chart stores them; empty when it has none.</summary>
        public IReadOnlyList<OfficeChartErrorBars> GetSeriesErrorBars(string seriesName, bool ignoreCase = true) {
            ArgumentNullException.ThrowIfNull(seriesName);
            IReadOnlyList<OfficeChartErrorBars>? result = null;
            bool found = ApplySeriesByName(seriesName, ignoreCase, series => result = ReadStoredErrorBars(series));
            if (!found) throw new InvalidOperationException($"Series '{seriesName}' was not found.");
            return result ?? Array.Empty<OfficeChartErrorBars>();
        }

        // The image export's reader, keeping the bars and their unset properties as stored.
        private IReadOnlyList<OfficeChartErrorBars>? ReadStoredErrorBars(OfficeXmlNode series) =>
            OfficeOpenXmlChartErrorBars.Read(series, ImageExportColorScheme(ExcelPartRef.Workbook(_document)), 100000, asStored: true);

        private sealed class ErrorBarSources {
            internal ErrorBarSources(string? plusFormula, IReadOnlyList<double>? plusValues, string? minusFormula, IReadOnlyList<double>? minusValues) {
                PlusFormula = plusFormula;
                PlusValues = plusValues;
                MinusFormula = minusFormula;
                MinusValues = minusValues;
            }

            internal string? PlusFormula { get; }
            internal IReadOnlyList<double>? PlusValues { get; }
            internal string? MinusFormula { get; }
            internal IReadOnlyList<double>? MinusValues { get; }
        }

        // Validates the request and resolves custom ranges, with their cached amounts, before any part changes.
        private ErrorBarSources PrepareErrorBars(OfficeChartErrorBars errorBars) {
            OfficeChartErrorBarValueType valueType = errorBars.ValueType;
            double value = errorBars.Value;
            OfficeChartErrorBarType type = errorBars.Type;
            OfficeChartErrorBarDirection direction = errorBars.Direction;
            string? plusRange = errorBars.PlusReference;
            string? minusRange = errorBars.MinusReference;
            OfficeLength? lineWidth = errorBars.Width;
            if (!Enum.IsDefined(typeof(OfficeChartErrorBarValueType), valueType)) throw new ArgumentOutOfRangeException(nameof(errorBars));
            if (!Enum.IsDefined(typeof(OfficeChartErrorBarType), type)) throw new ArgumentOutOfRangeException(nameof(errorBars));
            if (!Enum.IsDefined(typeof(OfficeChartErrorBarDirection), direction)) throw new ArgumentOutOfRangeException(nameof(errorBars));
            OfficeChartStyleBounds.ValidateLineWidth(lineWidth?.ToPoints(), nameof(errorBars), allowZero: true);
            if (valueType is OfficeChartErrorBarValueType.Fixed or OfficeChartErrorBarValueType.Percentage or OfficeChartErrorBarValueType.StandardDeviation
                && (double.IsNaN(value) || double.IsInfinity(value) || value < 0D)) {
                throw new ArgumentOutOfRangeException(nameof(errorBars), "The error amount must be finite and not negative.");
            }
            if (valueType != OfficeChartErrorBarValueType.Custom) {
                if (plusRange != null || minusRange != null) {
                    throw new ArgumentException("Plus and minus ranges apply only to custom error bars.", nameof(errorBars));
                }
                return new ErrorBarSources(null, null, null, null);
            }
            // Bars read back from a chart may carry literal amounts instead of ranges; they are written back as literals.
            IReadOnlyList<double>? plusLiteral = string.IsNullOrWhiteSpace(plusRange) && errorBars.PlusValues is { Count: > 0 } ? errorBars.PlusValues : null;
            IReadOnlyList<double>? minusLiteral = string.IsNullOrWhiteSpace(minusRange) && errorBars.MinusValues is { Count: > 0 } ? errorBars.MinusValues : null;
            if (string.IsNullOrWhiteSpace(plusRange) && string.IsNullOrWhiteSpace(minusRange) && plusLiteral == null && minusLiteral == null) {
                throw new ArgumentException("Custom error bars need a plus or a minus range.", nameof(errorBars));
            }

            ExcelSheet? owner = string.IsNullOrWhiteSpace(plusRange) && string.IsNullOrWhiteSpace(minusRange) ? null : ErrorBarRangeOwner();
            (string Formula, IReadOnlyList<double> Values)? plus = string.IsNullOrWhiteSpace(plusRange)
                ? null : ExcelChartRangeSeries.ResolveNumbers(owner!, plusRange!.TrimStart('='), nameof(errorBars));
            (string Formula, IReadOnlyList<double> Values)? minus = string.IsNullOrWhiteSpace(minusRange)
                ? null : ExcelChartRangeSeries.ResolveNumbers(owner!, minusRange!.TrimStart('='), nameof(errorBars));
            return new ErrorBarSources(plus?.Formula, plus?.Values ?? plusLiteral, minus?.Formula, minus?.Values ?? minusLiteral);
        }

        // Unqualified custom ranges belong to the chart's worksheet; for a chart sheet, to the worksheet of its data,
        // or the first visible worksheet when the data lives on OfficeIMO's hidden chart data sheet.
        private ExcelSheet ErrorBarRangeOwner() {
            if (_drawingHandle != null) return _drawingHandle.Sheet;
            string? dataSheet = DataRange?.SheetName;
            if (dataSheet != null && !_document.IsOwnedChartDataSheet(dataSheet)
                && _document.TryGetSheet(dataSheet, out ExcelSheet? sheet) && sheet != null) {
                return sheet;
            }
            return _document.Sheets.FirstOrDefault(candidate => !candidate.Hidden)
                ?? throw new InvalidOperationException("Custom error bar ranges need a visible worksheet.");
        }

        private static void ApplyErrorBars(OfficeXmlNode series, OfficeChartErrorBarValueType valueType, double value,
            OfficeChartErrorBarType type, OfficeChartErrorBarDirection direction, ErrorBarSources sources, bool endCap,
            OfficeColor? lineColor, OfficeLength? lineWidth) {
            bool scatter = IsSeriesUnder(series, "scatterChart") || IsSeriesUnder(series, "bubbleChart");
            if (!scatter && !IsSeriesUnder(series, "barChart") && !IsSeriesUnder(series, "lineChart") && !IsSeriesUnder(series, "areaChart")) {
                throw new InvalidOperationException("Error bars are only supported for 2-D bar/column, line, area, scatter, and bubble series.");
            }
            if (!scatter && direction == OfficeChartErrorBarDirection.X) {
                throw new InvalidOperationException("Horizontal (X) error bars need a scatter or bubble series.");
            }

            // Bar, line and area series have one set of bars along the value axis; scatter and bubble series one per direction.
            RemoveErrorBars(series, scatter ? direction : null);
            OfficeXmlNode bars = series.New(C, "errBars");
            // The direction is written only where the series has two axes to choose from.
            if (scatter) bars.Append(bars.NewVal(C, "errDir", direction == OfficeChartErrorBarDirection.X ? "x" : "y"));
            bars.Append(bars.NewVal(C, "errBarType", type switch {
                OfficeChartErrorBarType.Plus => "plus",
                OfficeChartErrorBarType.Minus => "minus",
                _ => "both"
            }));
            bars.Append(bars.NewVal(C, "errValType", valueType switch {
                OfficeChartErrorBarValueType.Percentage => "percentage",
                OfficeChartErrorBarValueType.StandardDeviation => "stdDev",
                OfficeChartErrorBarValueType.StandardError => "stdErr",
                OfficeChartErrorBarValueType.Custom => "cust",
                _ => "fixedVal"
            }));
            bars.Append(bars.NewVal(C, "noEndCap", !endCap));
            if (sources.PlusFormula != null || sources.PlusValues != null) {
                OfficeXmlNode plus = bars.Append(bars.New(C, "plus"));
                plus.Append(sources.PlusFormula != null
                    ? ExcelChartUtils.CreateNumberReference(plus, sources.PlusFormula, sources.PlusValues)
                    : ExcelChartUtils.CreateNumberLiteral(plus, sources.PlusValues!));
            }
            if (sources.MinusFormula != null || sources.MinusValues != null) {
                OfficeXmlNode minus = bars.Append(bars.New(C, "minus"));
                minus.Append(sources.MinusFormula != null
                    ? ExcelChartUtils.CreateNumberReference(minus, sources.MinusFormula, sources.MinusValues)
                    : ExcelChartUtils.CreateNumberLiteral(minus, sources.MinusValues!));
            }
            if (valueType is OfficeChartErrorBarValueType.Fixed or OfficeChartErrorBarValueType.Percentage or OfficeChartErrorBarValueType.StandardDeviation) {
                bars.Append(bars.NewVal(C, "val", value));
            }
            if (lineColor != null || lineWidth != null) {
                OfficeXmlNode props = bars.Append(bars.New(C, "spPr"));
                ApplyOptionalLine(props, lineColor, lineWidth);
            }

            // X bars come before Y bars when a scatter series has both.
            OfficeXmlNode other = series.Child(C, "errBars");
            if (other.Exists) {
                if (direction == OfficeChartErrorBarDirection.X) series.InsertBefore(bars, other);
                else other.InsertAfterSelf(bars);
            } else {
                series.InsertBefore(bars, FirstExistingChild(series, SeriesChildrenAfterErrorBars));
            }
        }

        private static void RemoveErrorBars(OfficeXmlNode series, OfficeChartErrorBarDirection? direction) {
            if (direction == null) {
                series.RemoveChildren(C, "errBars");
                return;
            }
            string token = direction == OfficeChartErrorBarDirection.X ? "x" : "y";
            foreach (OfficeXmlNode bars in series.Children(C, "errBars").ToList()) {
                // Bars without a direction run along the value axis.
                if (string.Equals(bars.Child(C, "errDir").Val() ?? "y", token, StringComparison.Ordinal)) bars.Remove();
            }
        }
    }
}
