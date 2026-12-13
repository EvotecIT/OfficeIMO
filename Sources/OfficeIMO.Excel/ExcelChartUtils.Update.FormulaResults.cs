using System.Globalization;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.Excel.OpenXml.ExcelChartXml;

namespace OfficeIMO.Excel {
    internal static partial class ExcelChartUtils {
        /// <summary>
        /// Writes current cell results over the values a chart stores for its source ranges, so that a viewer that does
        /// not read the cells draws what the workbook now holds.
        /// </summary>
        /// <param name="chartPart">The chart to update.</param>
        /// <param name="findSheet">Finds a worksheet by name, or returns null.</param>
        internal static void RefreshStoredValues(ExcelPartRef chartPart, Func<string, ExcelSheet?> findSheet) {
            OfficeXmlNode plotArea = GetPlotArea(chartPart);
            if (plotArea.IsNone) return;
            bool changed = false;
            foreach (OfficeXmlNode reference in plotArea.ContentDescendants(C, "numRef")) {
                changed |= RefreshStoredValues(reference, reference.Child(C, "numCache"), numeric: true, findSheet);
            }
            foreach (OfficeXmlNode reference in plotArea.ContentDescendants(C, "strRef")) {
                changed |= RefreshStoredValues(reference, reference.Child(C, "strCache"), numeric: false, findSheet);
            }
            if (changed) chartPart.SaveRoot();
        }

        private static bool RefreshStoredValues(OfficeXmlNode reference, OfficeXmlNode cache, bool numeric, Func<string, ExcelSheet?> findSheet) {
            if (cache.IsNone
                || !TryParseSheetQualifiedRange(reference.ChildText(C, "f"), out string sheetName, out string range)
                || !TryParseRange(range, out int firstRow, out int firstColumn, out int lastRow, out int lastColumn)) return false;

            // Excel leaves hidden cells out of the stored values, so positions only match cells when the counts agree.
            long cells = (long)(lastRow - firstRow + 1) * (lastColumn - firstColumn + 1);
            if (cells > MaxChartDataPoints || cache.Child(C, "ptCount").UInt32Val() != cells) return false;
            if (findSheet(sheetName) is not { } sheet) return false;

            var points = new Dictionary<uint, OfficeXmlNode>();
            foreach (OfficeXmlNode point in cache.Children(C, "pt")) {
                if (point.UInt32Attribute("idx") is uint pointIndex) points[pointIndex] = point;
            }

            bool changed = false;
            uint index = 0;
            for (int row = firstRow; row <= lastRow; row++) {
                for (int column = firstColumn; column <= lastColumn; column++, index++) {
                    if (!sheet.TryGetCellValueSnapshot(row, column, out ExcelNativeCellValueInfo? cell)
                        || !TryGetStoredValue(cell!, numeric, out string? value)) continue;
                    changed |= SetStoredPoint(cache, points, index, value, numeric);
                }
            }
            return changed;
        }

        // The text a chart stores for a cell; null when the point is missing. Returns false to keep what is stored:
        // for formulas without a result, and for numeric labels, which are stored with their number format applied.
        private static bool TryGetStoredValue(ExcelNativeCellValueInfo cell, bool numeric, out string? value) {
            value = null;
            switch (cell.OpenXmlType) {
                case null:
                case ExcelCellValueType.Number:
                    if (!numeric || !OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(cell.Text, NumberStyles.Float,
                        CultureInfo.InvariantCulture, out double number)) return false;
                    value = InvariantNumberText.Get(number);
                    return true;
                case ExcelCellValueType.String:
                case ExcelCellValueType.SharedString:
                case ExcelCellValueType.InlineString:
                    // Excel plots text as zero.
                    value = numeric ? "0" : Utilities.ExcelSanitizer.EncodeXString(cell.Text);
                    return true;
                case ExcelCellValueType.Error:
                    if (!numeric) value = cell.Text;
                    return true;
                default:
                    return false;
            }
        }

        private static bool SetStoredPoint(OfficeXmlNode cache, Dictionary<uint, OfficeXmlNode> points, uint index, string? value, bool numeric) {
            if (!points.TryGetValue(index, out OfficeXmlNode point)) {
                if (value == null) return false;
                uint next = points.Keys.Where(key => key > index).DefaultIfEmpty(uint.MaxValue).Min();
                point = cache.New(C, "pt").Attr("idx", index);
                point.Append(point.NewText(C, "v", value));
                OfficeXmlNode following = next != uint.MaxValue ? points[next] : cache.Child(C, "extLst");
                points[index] = cache.InsertBefore(point, following);
                return true;
            }

            if (value == null) {
                point.Remove();
                points.Remove(index);
                return true;
            }

            OfficeXmlNode stored = point.Child(C, "v");
            string current = stored.InnerText;
            if (current == value) return false;
            if (numeric && OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(current, NumberStyles.Float, CultureInfo.InvariantCulture, out double before)
                && InvariantNumberText.Get(before) == value) return false;
            if (stored.IsNone) point.Append(point.NewText(C, "v", value));
            else stored.SetInnerText(value);
            return true;
        }
    }
}
