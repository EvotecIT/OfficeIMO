using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;

using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        // Package copies may preserve malformed XML; invalid numeric style metadata must not abort copying valid cells.
        private static uint? ReadCopiedStyleIndex(string? value) => OfficeXmlViewValues.ParseUInt32(value);

        private static void RemapCopiedWorksheetStyles(OfficeXmlNode worksheet, ExcelWorksheetGrid grid, WorksheetStyleCopyMap styleMap) {
            if (ReferenceEquals(styleMap, WorksheetStyleCopyMap.Empty)) {
                return;
            }

            IReadOnlyDictionary<uint, uint> cellFormatMap = styleMap.CellFormats;
            bool needsDefaultStyle = cellFormatMap.TryGetValue(0U, out uint defaultStyle) && defaultStyle != 0U;
            Dictionary<int, uint>? rowStyles = needsDefaultStyle ? BuildRowStyleIndexMap(grid) : null;
            var columnStyles = needsDefaultStyle ? ReadColumnStyleIndexRanges(worksheet).ToArray() : Array.Empty<(int Min, int Max, uint StyleIndex)>();

            foreach (ExcelGridRow row in grid.Rows) {
                // Compact cells are remapped where they are stored, so the copy doesn't turn them into markup.
                int rowIndex = 0;
                for (int compact = 0; compact < row.CompactCount; compact++) {
                    ref ExcelStoredCell stored = ref row.CompactCellAt(compact);
                    if (stored.HasStyle) {
                        if (cellFormatMap.TryGetValue(stored.Style, out uint newStyleIndex)) stored.Style = newStyleIndex;
                        continue;
                    }

                    if (rowStyles == null) continue;
                    if (rowIndex == 0) rowIndex = CompactCellRowIndex(row);
                    if (!GetInheritedStyleIndex(rowIndex, stored.Column, rowStyles, columnStyles).HasValue) {
                        stored = new ExcelStoredCell(stored.Column, defaultStyle, hasStyle: true, stored.Type, stored.Value);
                    }
                }

                foreach (ExcelGridCell cell in row.MarkupCells) {
                    uint? oldStyleIndex = cell.StyleIndex;
                    if (oldStyleIndex.HasValue && cellFormatMap.TryGetValue(oldStyleIndex.Value, out uint newStyleIndex)) {
                        cell.StyleIndex = newStyleIndex;
                    } else if (!cell.Markup.HasAttribute("s") && rowStyles != null
                        && !GetEffectiveStyleIndex(cell, rowStyles, columnStyles).HasValue) {
                        cell.StyleIndex = defaultStyle;
                    }
                }
            }

            foreach (ExcelGridRow row in grid.Rows) {
                uint? oldStyleIndex = row.StyleIndex;
                if (oldStyleIndex.HasValue && cellFormatMap.TryGetValue(oldStyleIndex.Value, out uint newStyleIndex)) {
                    row.StyleIndex = newStyleIndex;
                }
            }

            foreach (OfficeXmlNode column in ExcelPartRef.ReadMaterializedColumnDefinitions(worksheet)) {
                uint? oldStyleIndex = ReadCopiedStyleIndex(column.Attribute("style"));
                if (oldStyleIndex.HasValue && cellFormatMap.TryGetValue(oldStyleIndex.Value, out uint newStyleIndex)) {
                    column.SetUInt32Attribute("style", newStyleIndex);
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

        private static IEnumerable<(int Min, int Max, uint StyleIndex)> ReadColumnStyleIndexRanges(OfficeXmlNode worksheet) {
            foreach (OfficeXmlNode column in ReadWorksheetColumnMarkup(worksheet)) {
                if (ReadCopiedStyleIndex(column.Attribute("style")) is not uint style) continue;
                string? min = column.Attribute("min");
                string? max = column.Attribute("max");
                uint? first = min == null ? 1U : ReadCopiedStyleIndex(min);
                uint? last = max == null ? first : ReadCopiedStyleIndex(max);
                if (first.HasValue && last.HasValue && first.Value >= 1U && first.Value <= last.Value && last.Value <= 16384U) {
                    yield return ((int)first.Value, (int)last.Value, style);
                }
            }
        }

        private static IEnumerable<OfficeXmlNode> ReadWorksheetColumnMarkup(OfficeXmlNode worksheet) {
            const int ns = OfficeXmlNamespaces.SpreadsheetML;
            foreach (OfficeXmlNode columns in worksheet.Children(ns, "cols")) {
                foreach (OfficeXmlNode column in columns.Children(ns, "col")) yield return column;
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

            return GetInheritedStyleIndex(row, column, rowStyleIndexes, columnStyleIndexes);
        }

        private static uint? GetInheritedStyleIndex(
            int row,
            int column,
            IReadOnlyDictionary<int, uint> rowStyleIndexes,
            IReadOnlyList<(int Min, int Max, uint StyleIndex)> columnStyleIndexes) {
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
