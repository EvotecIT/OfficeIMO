using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        /// <summary>
        /// Resolves the data range for a worksheet or table column by matching its header text.
        /// </summary>
        /// <param name="headerName">Header or table column name to match.</param>
        /// <param name="tableName">Optional table name, display name, or range. When omitted, the worksheet header row is scanned.</param>
        /// <param name="headerRow">Worksheet header row to scan when <paramref name="tableName"/> is omitted. Use 0 to scan the first row of the used range.</param>
        /// <param name="includeHeaderRow">Include the matched header cell in the returned range.</param>
        /// <param name="normalizeHeader">Normalize repeated whitespace before comparing headers.</param>
        /// <returns>A single-column A1 range for the matched column.</returns>
        public string GetColumnRangeByHeader(
            string headerName,
            string? tableName = null,
            int headerRow = 0,
            bool includeHeaderRow = false,
            bool normalizeHeader = true) {
            if (TryGetColumnRangeByHeader(headerName, tableName, headerRow, includeHeaderRow, normalizeHeader, out string range)) {
                return range;
            }

            string scope = string.IsNullOrWhiteSpace(tableName)
                ? $"worksheet '{Name}'"
                : $"table '{tableName}' on worksheet '{Name}'";
            throw new InvalidOperationException($"Column header '{headerName}' was not found in {scope}.");
        }

        /// <summary>
        /// Tries to resolve the data range for a worksheet or table column by matching its header text.
        /// </summary>
        public bool TryGetColumnRangeByHeader(
            string headerName,
            string? tableName,
            int headerRow,
            bool includeHeaderRow,
            bool normalizeHeader,
            out string range) {
            range = string.Empty;
            if (string.IsNullOrWhiteSpace(headerName)) {
                throw new ArgumentNullException(nameof(headerName));
            }

            if (!string.IsNullOrWhiteSpace(tableName)) {
                return TryGetTableColumnRangeByHeader(headerName, tableName!, includeHeaderRow, normalizeHeader, out range);
            }

            if (!_excelDocument.IsMaterializingDeferredDataSetImport) {
                if (headerRow <= 1 && _excelDocument.TryGetDirectTabularSaveCandidateHeaders(this, out string[] headers, out int lastRow)) {
                    for (int index = 0; index < headers.Length; index++) {
                        if (!HeadersMatch(headers[index], headerName, normalizeHeader)) {
                            continue;
                        }

                        int firstRow = includeHeaderRow ? 1 : 2;
                        range = BuildSingleColumnRange(firstRow, index + 1, Math.Max(firstRow, lastRow));
                        return true;
                    }

                    return false;
                }

                _excelDocument.MaterializeDeferredDataSetImport();
            }

            string usedRange = GetUsedRangeA1();
            if (!ExcelA1.TryParseRange(usedRange, out int usedStartRow, out int usedStartColumn, out int usedEndRow, out int usedEndColumn)) {
                return false;
            }

            int effectiveHeaderRow = headerRow > 0 ? headerRow : usedStartRow;
            if (effectiveHeaderRow < usedStartRow || effectiveHeaderRow > usedEndRow) {
                return false;
            }

            for (int column = usedStartColumn; column <= usedEndColumn; column++) {
                if (!TryGetCellText(effectiveHeaderRow, column, out string text)) {
                    continue;
                }

                if (!HeadersMatch(text, headerName, normalizeHeader)) {
                    continue;
                }

                int startRow = includeHeaderRow ? effectiveHeaderRow : effectiveHeaderRow + 1;
                int endRow = Math.Max(startRow, usedEndRow);
                range = BuildSingleColumnRange(startRow, column, endRow);
                return true;
            }

            return false;
        }

        private bool TryGetTableColumnRangeByHeader(
            string headerName,
            string tableName,
            bool includeHeaderRow,
            bool normalizeHeader,
            out string range) {
            range = string.Empty;
            if (!_excelDocument.IsMaterializingDeferredDataSetImport) {
                _excelDocument.MaterializeDeferredDataSetImport();
            }

            OfficeXmlNode table = FindTablePartByRangeNameOrDisplayName(tableName).Root;
            string? reference = table.Attribute("ref");
            uint headerRowCount = ReadLayoutUInt32(table, "headerRowCount") ?? 1U;
            if (reference == null || headerRowCount == 0) return false;
            if (!ExcelA1.TryParseRange(reference, out int startRow, out int startColumn, out int endRow, out _)) return false;

            int columnOffset = 0;
            foreach (OfficeXmlNode tableColumn in TableColumnsOf(table)) {
                if (HeadersMatch(Utilities.ExcelSanitizer.DecodeXString(tableColumn.Attribute("name") ?? string.Empty), headerName, normalizeHeader)) {
                    int column = startColumn + columnOffset;
                    int firstRow = includeHeaderRow ? startRow : startRow + (int)headerRowCount;
                    int totalsRows = ReadLayoutBoolean(table, "totalsRowShown")
                        ? Math.Max(1, (int)(ReadLayoutUInt32(table, "totalsRowCount") ?? 1U)) : 0;
                    int lastRow = Math.Max(firstRow, endRow - totalsRows);
                    range = BuildSingleColumnRange(firstRow, column, lastRow);
                    return true;
                }
                columnOffset++;
            }

            return false;
        }

        private static bool HeadersMatch(string? actual, string expected, bool normalizeHeader) {
            string normalizedActual = ExcelHeaderNameHelper.NormalizeHeader(actual, normalizeHeader);
            string normalizedExpected = ExcelHeaderNameHelper.NormalizeHeader(expected, normalizeHeader);
            return string.Equals(normalizedActual, normalizedExpected, StringComparison.OrdinalIgnoreCase);
        }

        private static string BuildSingleColumnRange(int startRow, int column, int endRow) {
            string start = ExcelA1.CellReference(startRow, column);
            string end = ExcelA1.CellReference(endRow, column);
            return $"{start}:{end}";
        }
    }
}
