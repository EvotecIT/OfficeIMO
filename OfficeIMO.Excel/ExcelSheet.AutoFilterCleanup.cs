using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        internal void CleanupAutoFilterArtifacts() {
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            ExcelPartRef worksheet = ExcelPartRef.WorksheetForMetadata(this);
            var tableRanges = new List<(int RowStart, int ColumnStart, int RowEnd, int ColumnEnd)>();
            foreach (ExcelPartRef tablePart in worksheet.PartsOfKind(ExcelPartKind.Table)) {
                OfficeXmlNode table = tablePart.Root;
                string? tableRange = table.Attribute("ref");
                if (string.IsNullOrWhiteSpace(tableRange)) continue;

                OfficeXmlNode tableAutoFilter = table.Child(spreadsheet, "autoFilter");
                if (!ExcelA1.TryParseRange(tableRange!, out int firstRow, out int firstColumn, out int lastRow, out int lastColumn)) {
                    tableAutoFilter.Remove();
                    DeferPartSave(tablePart);
                    continue;
                }

                tableRanges.Add((firstRow, firstColumn, lastRow, lastColumn));
                if (tableAutoFilter.IsNone) continue;

                // The filter covers the header and data rows, ending before the totals row.
                int totalsRows = (int)(ReadLayoutUInt32(table, "totalsRowCount") ?? 0U);
                string filterRange = totalsRows > 0 && lastRow - totalsRows >= firstRow
                    ? ExcelA1.CellReference(firstRow, firstColumn) + ":" + ExcelA1.CellReference(lastRow - totalsRows, lastColumn)
                    : tableRange!;
                if (!string.Equals(tableAutoFilter.Attribute("ref"), filterRange, StringComparison.OrdinalIgnoreCase)) {
                    tableAutoFilter.SetAttribute("ref", filterRange);
                }

                NormalizeAutoFilterColumns(tableAutoFilter, lastColumn - firstColumn + 1);
                DeferPartSave(tablePart);
            }

            OfficeXmlNode worksheetAutoFilter = WorksheetMetadataRoot.Child(spreadsheet, "autoFilter");
            if (worksheetAutoFilter.IsNone) return;

            string? worksheetRange = worksheetAutoFilter.Attribute("ref");
            if (string.IsNullOrWhiteSpace(worksheetRange) || !ExcelA1.TryParseRange(worksheetRange!, out int wsR1, out int wsC1, out int wsR2, out int wsC2)) {
                worksheetAutoFilter.Remove();
                return;
            }

            NormalizeAutoFilterColumns(worksheetAutoFilter, wsC2 - wsC1 + 1);
            if (tableRanges.Any(tableRange => RangesOverlap(tableRange, (wsR1, wsC1, wsR2, wsC2)))) worksheetAutoFilter.Remove();
        }

        private static void NormalizeAutoFilterColumns(OfficeXmlNode autoFilter, int width) {
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            var seen = new HashSet<uint>();
            OfficeXmlNode column = autoFilter.Child(spreadsheet, "filterColumn");
            while (column.Exists) {
                OfficeXmlNode next = column.NextSiblingNamed(spreadsheet, "filterColumn");
                uint? id = ReadLayoutUInt32(column, "colId");
                if (!id.HasValue || id.Value >= width || !seen.Add(id.Value) || column.FirstChild.IsNone) column.Remove();
                column = next;
            }
        }

        private static bool RangesOverlap((int RowStart, int ColumnStart, int RowEnd, int ColumnEnd) first, (int RowStart, int ColumnStart, int RowEnd, int ColumnEnd) second) {
            return first.RowStart <= second.RowEnd &&
                   first.RowEnd >= second.RowStart &&
                   first.ColumnStart <= second.ColumnEnd &&
                   first.ColumnEnd >= second.ColumnStart;
        }
    }
}
