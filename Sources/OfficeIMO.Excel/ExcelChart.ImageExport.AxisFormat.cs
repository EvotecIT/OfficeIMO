using System.Globalization;
using OfficeIMO.Drawing;
using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.Excel.OpenXml.ExcelChartXml;

namespace OfficeIMO.Excel {
    public sealed partial class ExcelChart {
        private const int ImageExportMaxAxisNumberFormatLength = 1024;

        private static string? GetImageExportHorizontalAxisNumberFormat(OfficeXmlNode plotArea, OfficeXmlNode categoryAxis, OfficeXmlNode valueAxis, SourceFormatReader cells) {
            string? valueAxisNumberFormat = GetImageExportAxisNumberFormat(valueAxis, cells);
            if (HasHorizontalBarChart(plotArea)) {
                return valueAxisNumberFormat;
            }

            return categoryAxis.Is(C, "valAx") ? GetImageExportAxisNumberFormat(categoryAxis, cells) : null;
        }

        private static string? GetImageExportVerticalAxisNumberFormat(OfficeXmlNode plotArea, OfficeXmlNode categoryAxis, OfficeXmlNode valueAxis, SourceFormatReader cells) {
            if (!HasHorizontalBarChart(plotArea)) {
                return GetImageExportAxisNumberFormat(valueAxis, cells);
            }

            return categoryAxis.Is(C, "valAx") ? GetImageExportAxisNumberFormat(categoryAxis, cells) : null;
        }

        // The export's own diagnostics name formats that are not drawn, so the shared reader's note is taken back.
        private static string? GetImageExportCategoryAxisNumberFormat(OfficeXmlNode categoryAxis, SourceFormatReader cells, out bool unsupported) {
            int checkpoint = OfficeOpenXmlChartFidelityScope.Checkpoint;
            string? format = OfficeOpenXmlChartCategoryDetails.ReadNumberFormat(categoryAxis, cells.Cells);
            unsupported = OfficeOpenXmlChartFidelityScope.Checkpoint > checkpoint;
            OfficeOpenXmlChartFidelityScope.RollBack(checkpoint);
            if (format == null && !unsupported && OfficeOpenXmlChartSourceFormats.FollowsCells(categoryAxis) &&
                HasUnresolvedSourceFormats(categoryAxis.Parent, categoryAxis, cells, withoutCache: true))
                return ReadStoredAxisFormat(categoryAxis);
            return format;
        }

        private static (double? Divisor, string? Label) GetImageExportHorizontalAxisDisplayUnit(OfficeXmlNode plotArea, OfficeXmlNode categoryAxis, OfficeXmlNode valueAxis) {
            (double? Divisor, string? Label) valueAxisDisplayUnit = GetImageExportAxisDisplayUnit(valueAxis);
            if (HasHorizontalBarChart(plotArea)) {
                return valueAxisDisplayUnit;
            }

            return categoryAxis.Is(C, "valAx") ? GetImageExportAxisDisplayUnit(categoryAxis) : default;
        }

        private static (double? Divisor, string? Label) GetImageExportVerticalAxisDisplayUnit(OfficeXmlNode plotArea, OfficeXmlNode categoryAxis, OfficeXmlNode valueAxis) {
            if (!HasHorizontalBarChart(plotArea)) {
                return GetImageExportAxisDisplayUnit(valueAxis);
            }

            return categoryAxis.Is(C, "valAx") ? GetImageExportAxisDisplayUnit(categoryAxis) : default;
        }

        private static (double? Minimum, double? Maximum, double? MajorUnit, double? MinorUnit) GetImageExportHorizontalAxisScale(OfficeXmlNode plotArea, OfficeXmlNode categoryAxis, OfficeXmlNode valueAxis) {
            if (HasHorizontalBarChart(plotArea)) {
                return GetImageExportAxisScale(valueAxis);
            }

            return categoryAxis.Is(C, "valAx") ? GetImageExportAxisScale(categoryAxis) : default;
        }

        private static (double? Minimum, double? Maximum, double? MajorUnit, double? MinorUnit) GetImageExportVerticalAxisScale(OfficeXmlNode plotArea, OfficeXmlNode categoryAxis, OfficeXmlNode valueAxis) {
            if (!HasHorizontalBarChart(plotArea)) {
                return GetImageExportAxisScale(valueAxis);
            }

            return categoryAxis.Is(C, "valAx") ? GetImageExportAxisScale(categoryAxis) : default;
        }

        private static OfficeChartAxisTickMark GetImageExportHorizontalAxisMajorTickMark(OfficeXmlNode plotArea, OfficeXmlNode categoryAxis, OfficeXmlNode valueAxis) {
            if (HasHorizontalBarChart(plotArea)) {
                return GetImageExportAxisTickMark(valueAxis, major: true);
            }

            return GetImageExportAxisTickMark(categoryAxis, major: true);
        }

        private static OfficeChartAxisTickMark GetImageExportVerticalAxisMajorTickMark(OfficeXmlNode plotArea, OfficeXmlNode categoryAxis, OfficeXmlNode valueAxis) {
            if (!HasHorizontalBarChart(plotArea)) {
                return GetImageExportAxisTickMark(valueAxis, major: true);
            }

            return GetImageExportAxisTickMark(categoryAxis, major: true);
        }

        private static OfficeChartAxisTickMark GetImageExportHorizontalAxisMinorTickMark(OfficeXmlNode plotArea, OfficeXmlNode categoryAxis, OfficeXmlNode valueAxis) {
            if (HasHorizontalBarChart(plotArea)) {
                return GetImageExportAxisTickMark(valueAxis, major: false);
            }

            return GetImageExportAxisTickMark(categoryAxis, major: false);
        }

        private static OfficeChartAxisTickMark GetImageExportVerticalAxisMinorTickMark(OfficeXmlNode plotArea, OfficeXmlNode categoryAxis, OfficeXmlNode valueAxis) {
            if (!HasHorizontalBarChart(plotArea)) {
                return GetImageExportAxisTickMark(valueAxis, major: false);
            }

            return GetImageExportAxisTickMark(categoryAxis, major: false);
        }

        private static OfficeChartAxisTickLabelPosition GetImageExportHorizontalAxisTickLabelPosition(OfficeXmlNode plotArea, OfficeXmlNode categoryAxis, OfficeXmlNode valueAxis) {
            if (HasHorizontalBarChart(plotArea)) {
                return GetImageExportAxisTickLabelPosition(valueAxis);
            }

            return GetImageExportAxisTickLabelPosition(categoryAxis);
        }

        private static OfficeChartAxisTickLabelPosition GetImageExportVerticalAxisTickLabelPosition(OfficeXmlNode plotArea, OfficeXmlNode categoryAxis, OfficeXmlNode valueAxis) {
            if (!HasHorizontalBarChart(plotArea)) {
                return GetImageExportAxisTickLabelPosition(valueAxis);
            }

            return GetImageExportAxisTickLabelPosition(categoryAxis);
        }

        private static bool GetImageExportReverseCategoryAxis(OfficeXmlNode categoryAxis) =>
            (categoryAxis.Is(C, "catAx") || categoryAxis.Is(C, "dateAx")) &&
            categoryAxis.Child(C, "scaling").Child(C, "orientation").Val() == "maxMin";

        private static bool HasImageExportCategoryAxisOrientation(OfficeXmlNode categoryAxis) =>
            (categoryAxis.Is(C, "catAx") || categoryAxis.Is(C, "dateAx")) &&
            categoryAxis.Child(C, "scaling").Child(C, "orientation").Val() != null;

        private static string? GetImageExportAxisNumberFormat(OfficeXmlNode axis, SourceFormatReader cells) {
            string? stored = axis.Child(C, "numFmt").Attribute("formatCode");
            string? value = !axis.Is(C, "valAx") || !OfficeOpenXmlChartSourceFormats.FollowsCells(axis) ? stored
                : OfficeOpenXmlChartSourceFormats.ReadValueAxis(axis, cells.Cells) ??
                    (HasUnresolvedSourceFormats(axis.Parent, axis, cells, withoutCache: true) ? ReadStoredAxisFormat(axis) : null) ?? "General";
            return string.IsNullOrWhiteSpace(value) ? null : value!.Trim();
        }

        // Excel stores the format of the cells with the axis, which stands in for cells and points without a known one.
        private static string? ReadStoredAxisFormat(OfficeXmlNode axis) =>
            axis.Child(C, "numFmt").Attribute("formatCode") is string stored && !OfficeOpenXmlChartSourceFormats.IsGeneral(stored) ? stored.Trim() : null;

        private static OfficeChartAxisTickMark GetImageExportAxisTickMark(OfficeXmlNode axis, bool major) {
            string? value = axis.Child(C, major ? "majorTickMark" : "minorTickMark").Val();
            return value switch {
                "in" => OfficeChartAxisTickMark.Inside,
                "out" => OfficeChartAxisTickMark.Outside,
                "cross" => OfficeChartAxisTickMark.Cross,
                _ => OfficeChartAxisTickMark.None
            };
        }

        private static OfficeChartAxisTickLabelPosition GetImageExportAxisTickLabelPosition(OfficeXmlNode axis) {
            string? value = axis.Child(C, "tickLblPos").Val();
            return value switch {
                "none" => OfficeChartAxisTickLabelPosition.None,
                "low" => OfficeChartAxisTickLabelPosition.Low,
                "high" => OfficeChartAxisTickLabelPosition.High,
                _ => OfficeChartAxisTickLabelPosition.NextTo
            };
        }

        private static (double? Divisor, string? Label) GetImageExportAxisDisplayUnit(OfficeXmlNode axis) =>
            ImageExportReadDisplayUnits(axis);

        private static (double? Minimum, double? Maximum, double? MajorUnit, double? MinorUnit) GetImageExportAxisScale(OfficeXmlNode axis) {
            OfficeXmlNode scaling = axis.Child(C, "scaling");
            double? minimum = TryGetFiniteAxisValue(scaling.Child(C, "min").DoubleVal(), out double minValue) ? minValue : null;
            double? maximum = TryGetFiniteAxisValue(scaling.Child(C, "max").DoubleVal(), out double maxValue) ? maxValue : null;
            double? majorUnit = TryGetPositiveAxisValue(axis.Child(C, "majorUnit").DoubleVal(), out double majorValue) ? majorValue : null;
            double? minorUnit = TryGetPositiveAxisValue(axis.Child(C, "minorUnit").DoubleVal(), out double minorValue) ? minorValue : null;
            return (minimum, maximum, majorUnit, minorUnit);
        }

        private static bool TryGetFiniteAxisValue(double? value, out double result) {
            result = value.GetValueOrDefault();
            return value.HasValue && !double.IsNaN(result) && !double.IsInfinity(result);
        }

        private static bool TryGetPositiveAxisValue(double? value, out double result) {
            if (TryGetFiniteAxisValue(value, out result) && result > 0D) {
                return true;
            }

            result = default;
            return false;
        }

        private static bool HasUnsupportedImageExportAxisNumberFormat(OfficeXmlNode chartSpace, SourceFormatReader cells) {
            // Labels, category names and data tables of charts without axes read their cells too.
            if (cells.UsedStoredFormats) return true;
            foreach (OfficeXmlNode plotArea in chartSpace.Descendants(C, "plotArea")) {
                foreach (OfficeXmlNode axis in plotArea.Children()) {
                    if (!axis.Is(C, "valAx") && !axis.Is(C, "catAx") && !axis.Is(C, "dateAx")) continue;
                    if (OfficeOpenXmlChartSourceFormats.FollowsCells(axis) &&
                        HasUnresolvedSourceFormats(plotArea, axis, cells)) return true;
                }
                OfficeXmlNode categoryAxis = ResolveImageExportCategoryAxis(plotArea);
                OfficeXmlNode valueAxis = ResolveImageExportValueAxis(plotArea);

                string? horizontalFormatCode = GetImageExportHorizontalAxisNumberFormat(plotArea, categoryAxis, valueAxis, cells);
                if (horizontalFormatCode != null && !IsSimpleSupportedImageExportAxisNumberFormat(horizontalFormatCode)) {
                    return true;
                }

                string? verticalFormatCode = GetImageExportVerticalAxisNumberFormat(plotArea, categoryAxis, valueAxis, cells);
                if (verticalFormatCode != null && !IsSimpleSupportedImageExportAxisNumberFormat(verticalFormatCode)) {
                    return true;
                }
            }

            return false;
        }

        private static bool HasUnsupportedImageExportCategoryAxisNumberFormat(OfficeXmlNode chartSpace, SourceFormatReader cells) {
            foreach (OfficeXmlNode plotArea in chartSpace.Descendants(C, "plotArea")) {
                foreach (OfficeXmlNode axis in plotArea.Children(C, "catAx")) {
                    if (HasUnsupportedImageExportCategoryAxisNumberFormatCore(axis, cells)) {
                        return true;
                    }
                }

                foreach (OfficeXmlNode axis in plotArea.Children(C, "dateAx")) {
                    if (HasUnsupportedImageExportCategoryAxisNumberFormatCore(axis, cells)) {
                        return true;
                    }
                }
            }

            return false;
        }

        private static bool HasUnsupportedImageExportCategoryAxisNumberFormatCore(OfficeXmlNode axis, SourceFormatReader cells) {
            GetImageExportCategoryAxisNumberFormat(axis, cells, out bool unsupported);
            return unsupported;
        }

        private static bool IsSimpleSupportedImageExportAxisNumberFormat(string formatCode) {
            if (string.Equals(formatCode, "General", StringComparison.OrdinalIgnoreCase)) {
                return true;
            }

            return formatCode.Length <= ImageExportMaxAxisNumberFormatLength &&
                OfficeIMO.OpenXml.Internal.OfficeOpenXmlChartSecondaryAxis.IsDrawableNumberFormat(formatCode);
        }
    }
}
