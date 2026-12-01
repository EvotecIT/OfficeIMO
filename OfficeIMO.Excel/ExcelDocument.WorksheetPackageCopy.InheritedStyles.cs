using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        // Package copies may preserve malformed XML; invalid numeric style metadata must not abort copying valid cells.
        private static uint? ReadCopiedStyleIndex(UInt32Value? value) =>
            OfficeXmlViewValues.ParseUInt32(value?.InnerText);

        private static void RemapCopiedWorksheetStyles(Worksheet worksheet, ExcelWorksheetGrid grid, WorksheetStyleCopyMap styleMap) {
            if (ReferenceEquals(styleMap, WorksheetStyleCopyMap.Empty)) {
                return;
            }

            IReadOnlyDictionary<uint, uint> cellFormatMap = styleMap.CellFormats;
            bool needsDefaultStyle = cellFormatMap.TryGetValue(0U, out uint defaultStyle) && defaultStyle != 0U;
            Dictionary<int, uint>? rowStyles = needsDefaultStyle ? BuildRowStyleIndexMap(grid) : null;
            var columnStyles = needsDefaultStyle ? ReadColumnStyleIndexRanges(worksheet).ToArray() : Array.Empty<(int Min, int Max, uint StyleIndex)>();

            foreach (ExcelGridCell cell in ExcelWorksheetScan.Cells(grid)) {
                uint? oldStyleIndex = cell.StyleIndex;
                if (oldStyleIndex.HasValue && cellFormatMap.TryGetValue(oldStyleIndex.Value, out uint newStyleIndex)) {
                    cell.StyleIndex = newStyleIndex;
                } else if (!cell.Markup.HasAttribute("s") && rowStyles != null
                    && !GetEffectiveStyleIndex(cell, rowStyles, columnStyles).HasValue) {
                    cell.StyleIndex = defaultStyle;
                }
            }

            foreach (ExcelGridRow row in grid.Rows) {
                uint? oldStyleIndex = row.StyleIndex;
                if (oldStyleIndex.HasValue && cellFormatMap.TryGetValue(oldStyleIndex.Value, out uint newStyleIndex)) {
                    row.StyleIndex = newStyleIndex;
                }
            }

            foreach (Column column in worksheet.Descendants<Column>()) {
                uint? oldStyleIndex = ReadCopiedStyleIndex(column.Style);
                if (oldStyleIndex.HasValue && cellFormatMap.TryGetValue(oldStyleIndex.Value, out uint newStyleIndex)) {
                    column.Style = newStyleIndex;
                }
            }
        }

        private static Dictionary<int, uint> BuildRowStyleIndexMap(ExcelWorksheetGrid grid) {
            var rowStyles = new Dictionary<int, uint>();
            foreach (ExcelGridRow row in grid.Rows) {
                if (row.Markup.BooleanAttribute("customFormat") != false
                    && row.StyleIndex is uint style
                    && row.RowIndex is uint index && index >= 1U && index <= 1048576U
                    && !rowStyles.ContainsKey((int)index)) {
                    rowStyles.Add((int)index, style);
                }
            }
            return rowStyles;
        }

        private static IEnumerable<(int Min, int Max, uint StyleIndex)> ReadColumnStyleIndexRanges(Worksheet worksheet) {
            foreach (Column column in worksheet.Elements<Columns>().SelectMany(columns => columns.Elements<Column>())) {
                if (ReadCopiedStyleIndex(column.Style) is not uint style) continue;
                uint? first = column.Min == null ? 1U : ReadCopiedStyleIndex(column.Min);
                uint? last = column.Max == null ? first : ReadCopiedStyleIndex(column.Max);
                if (first.HasValue && last.HasValue && first.Value >= 1U && first.Value <= last.Value && last.Value <= 16384U) {
                    yield return ((int)first.Value, (int)last.Value, style);
                }
            }
        }

        private static uint? GetEffectiveStyleIndex(
            ExcelGridCell cell,
            IReadOnlyDictionary<int, uint> rowStyleIndexes,
            IReadOnlyList<(int Min, int Max, uint StyleIndex)> columnStyleIndexes) {
            if (cell.Markup.HasAttribute("s")) {
                return cell.StyleIndex;
            }

            if (!ExcelA1.TryParseCellReferenceFast(cell.Reference, out int row, out int column)) {
                return null;
            }

            if (rowStyleIndexes.TryGetValue(row, out uint rowStyleIndex)) {
                return rowStyleIndex;
            }

            foreach (var columnStyle in columnStyleIndexes) {
                if (column >= columnStyle.Min && column <= columnStyle.Max) {
                    return columnStyle.StyleIndex;
                }
            }

            return null;
        }
    }
}
