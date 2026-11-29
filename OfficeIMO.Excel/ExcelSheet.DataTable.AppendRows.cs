using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using System.Data;
using System.Globalization;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private bool TryInsertDataTableByAppendingRows(DataTable table, int startRow, int startColumn, bool includeHeaders, CancellationToken ct) {
            int columnCount = table.Columns.Count;
            int rowsCount = table.Rows.Count + (includeHeaders ? 1 : 0);
            if (columnCount == 0 || rowsCount == 0) {
                return true;
            }

            if (startColumn + columnCount - 1 > ExcelA1.MaxColumns || startRow + rowsCount - 1 > ExcelA1.MaxRows) {
                return false;
            }

            bool applied = false;
            System.Threading.ReaderWriterLockSlim? lck = _excelDocument._lock;
            if (lck == null) {
                try { lck = _excelDocument.EnsureLock(); } catch { lck = null; }
            }

            Locking.ExecuteWrite(lck, () => applied = TryInsertDataTableByAppendingRowsCore(table, startRow, startColumn, includeHeaders, ct));
            return applied;
        }

        private bool TryInsertDataTableByAppendingRowsCore(DataTable table, int startRow, int startColumn, bool includeHeaders, CancellationToken ct) {
            var sheetData = GetOrCreateSheetData();
            if (!TryGetEarlierTabularBounds(OfficeXmlNode.FromSdk(sheetData), startRow,
                out int minExistingRow, out int minExistingColumn, out int maxExistingRow, out int maxExistingColumn)) return false;

            int columnCount = table.Columns.Count;
            string[] columnReferencePrefixes = BuildColumnReferencePrefixes(startColumn, columnCount);

            string?[] numberFormats = BuildDataTableNumberFormats(table);
            var stylePlanner = new StylePlanner();
            bool hasObjectColumn = false;
            foreach (DataColumn column in table.Columns) {
                if (column.DataType == typeof(object)) {
                    hasObjectColumn = true;
                    break;
                }
            }

            foreach (string? numberFormat in numberFormats) {
                stylePlanner.NoteNumberFormat(numberFormat);
            }

            if (hasObjectColumn) {
                stylePlanner.NoteNumberFormat(DataTableDateTimeNumberFormat);
                stylePlanner.NoteNumberFormat(DataTableTimeSpanNumberFormat);
            }

            stylePlanner.ApplyTo(_excelDocument);
            var styleIndexes = new uint?[numberFormats.Length];
            for (int i = 0; i < numberFormats.Length; i++) {
                if (stylePlanner.TryGetCellFormatIndex(numberFormats[i], out uint styleIndex)) {
                    styleIndexes[i] = styleIndex;
                }
            }

            uint? objectDateTimeStyleIndex = null;
            uint? objectTimeSpanStyleIndex = null;
            if (hasObjectColumn) {
                if (stylePlanner.TryGetCellFormatIndex(DataTableDateTimeNumberFormat, out uint dateTimeStyleIndex)) {
                    objectDateTimeStyleIndex = dateTimeStyleIndex;
                }

                if (stylePlanner.TryGetCellFormatIndex(DataTableTimeSpanNumberFormat, out uint timeSpanStyleIndex)) {
                    objectTimeSpanStyleIndex = timeSpanStyleIndex;
                }
            }

            var columnKinds = BuildDataTableAppendColumnKinds(table);
            int cellCount = (table.Rows.Count + (includeHeaders ? 1 : 0)) * columnCount;
            bool useDirectStringCells = false;
            Dictionary<string, int>? sharedStringIndexes = null;
            int rowIndex = startRow;
            bool canCancel = ct.CanBeCanceled;
            List<Row>? pendingRows = canCancel ? new List<Row>(table.Rows.Count + (includeHeaders ? 1 : 0)) : null;

            if (includeHeaders) {
                Row headerRow = CreateDataTableHeaderRow(rowIndex++, columnReferencePrefixes, table, useDirectStringCells, ref sharedStringIndexes, canCancel, ct);
                if (pendingRows != null) {
                    pendingRows.Add(headerRow);
                } else {
                    sheetData.Append(headerRow);
                }
            }

            foreach (DataRow dataRow in table.Rows) {
                if (canCancel) {
                    ct.ThrowIfCancellationRequested();
                }

                Row valueRow = canCancel
                    ? CreateDataTableValueRow(rowIndex++, columnReferencePrefixes, dataRow, columnKinds, styleIndexes, objectDateTimeStyleIndex, objectTimeSpanStyleIndex, useDirectStringCells, ref sharedStringIndexes, canCancel, ct)
                    : CreateDataTableValueRow(rowIndex++, columnReferencePrefixes, dataRow, columnKinds, styleIndexes, objectDateTimeStyleIndex, objectTimeSpanStyleIndex, useDirectStringCells, ref sharedStringIndexes);
                if (pendingRows != null) {
                    pendingRows.Add(valueRow);
                } else {
                    sheetData.Append(valueRow);
                }
            }

            if (pendingRows != null) {
                foreach (var pendingRow in pendingRows) {
                    sheetData.Append(pendingRow);
                }
            }

            ClearHeaderCacheForPreparedAppend();
            int lastRow = startRow + table.Rows.Count + (includeHeaders ? 1 : 0) - 1;
            int lastColumn = startColumn + columnCount - 1;
            int dimensionMinRow = minExistingRow == int.MaxValue ? startRow : Math.Min(minExistingRow, startRow);
            int dimensionMinColumn = minExistingColumn == int.MaxValue ? startColumn : Math.Min(minExistingColumn, startColumn);
            int dimensionMaxRow = Math.Max(maxExistingRow, lastRow);
            int dimensionMaxColumn = Math.Max(maxExistingColumn, lastColumn);
            SetSheetDimensionReference(dimensionMinRow, dimensionMinColumn, dimensionMaxRow, dimensionMaxColumn);
            _requiresSavePreparation = false;
            return true;
        }

        internal bool TryInsertTabularRowSourceForDeferredMaterialization(IExcelSheetTabularRowSource source, int startRow = 1, int startColumn = 1, bool includeHeaders = true, CancellationToken ct = default, bool preserveMissingValues = true) {
            ArgumentNullException.ThrowIfNull(source);
            ArgumentOutOfRangeException.ThrowIfLessThan(startRow, 1);
            ArgumentOutOfRangeException.ThrowIfLessThan(startColumn, 1);

            int columnCount = source.ColumnCount;
            int rowsCount = source.RowCount + (includeHeaders ? 1 : 0);
            if (columnCount == 0 || rowsCount == 0) {
                return true;
            }

            if (startColumn + columnCount - 1 > ExcelA1.MaxColumns || startRow + rowsCount - 1 > ExcelA1.MaxRows) {
                return false;
            }

            bool applied = false;
            System.Threading.ReaderWriterLockSlim? lck = _excelDocument._lock;
            if (lck == null) {
                try { lck = _excelDocument.EnsureLock(); } catch { lck = null; }
            }

            Locking.ExecuteWrite(lck, () => applied = TryInsertTabularRowSourceByAppendingRowsCore(source, startRow, startColumn, includeHeaders, ct, preserveMissingValues));
            return applied;
        }

        private bool TryInsertTabularRowSourceByAppendingRowsCore(IExcelSheetTabularRowSource source, int startRow, int startColumn, bool includeHeaders, CancellationToken ct, bool preserveMissingValues) {
            var sheetData = GetOrCreateSheetData();
            if (!TryGetEarlierTabularBounds(OfficeXmlNode.FromSdk(sheetData), startRow,
                out int minExistingRow, out int minExistingColumn, out int maxExistingRow, out int maxExistingColumn)) return false;

            int columnCount = source.ColumnCount;
            string[] columnReferencePrefixes = BuildColumnReferencePrefixes(startColumn, columnCount);

            string?[] numberFormats = BuildTabularRowSourceNumberFormats(source);
            var stylePlanner = new StylePlanner();
            bool hasObjectColumn = false;
            for (int i = 0; i < columnCount; i++) {
                if (source.GetColumnType(i) == typeof(object)) {
                    hasObjectColumn = true;
                    break;
                }
            }

            foreach (string? numberFormat in numberFormats) {
                stylePlanner.NoteNumberFormat(numberFormat);
            }

            if (hasObjectColumn) {
                stylePlanner.NoteNumberFormat(DataTableDateTimeNumberFormat);
                stylePlanner.NoteNumberFormat(DataTableTimeSpanNumberFormat);
            }

            stylePlanner.ApplyTo(_excelDocument);
            var styleIndexes = new uint?[numberFormats.Length];
            for (int i = 0; i < numberFormats.Length; i++) {
                if (stylePlanner.TryGetCellFormatIndex(numberFormats[i], out uint styleIndex)) {
                    styleIndexes[i] = styleIndex;
                }
            }

            uint? objectDateTimeStyleIndex = null;
            uint? objectTimeSpanStyleIndex = null;
            if (hasObjectColumn) {
                if (stylePlanner.TryGetCellFormatIndex(DataTableDateTimeNumberFormat, out uint dateTimeStyleIndex)) {
                    objectDateTimeStyleIndex = dateTimeStyleIndex;
                }

                if (stylePlanner.TryGetCellFormatIndex(DataTableTimeSpanNumberFormat, out uint timeSpanStyleIndex)) {
                    objectTimeSpanStyleIndex = timeSpanStyleIndex;
                }
            }

            var columnKinds = BuildTabularAppendColumnKinds(source);
            int rowCount = source.RowCount;
            int cellCount = (rowCount + (includeHeaders ? 1 : 0)) * columnCount;
            bool useDirectStringCells = cellCount >= 4096 && columnCount > 1;
            Dictionary<string, int>? sharedStringIndexes = null;
            int rowIndex = startRow;
            bool canCancel = ct.CanBeCanceled;
            List<Row>? pendingRows = canCancel ? new List<Row>(rowCount + (includeHeaders ? 1 : 0)) : null;
            object?[]? flatValues = null;
            bool useFlatValues = source.TryGetFlatValues(out var sourceFlatValues, out int flatColumnCount) && flatColumnCount == columnCount;
            if (useFlatValues) {
                flatValues = sourceFlatValues;
            }

            Row? firstAppendedRow = null;
            try {
                if (includeHeaders) {
                    Row headerRow = CreateTabularRowSourceHeaderRow(rowIndex++, columnReferencePrefixes, source, useDirectStringCells, ref sharedStringIndexes, canCancel, ct);
                    if (pendingRows != null) {
                        pendingRows.Add(headerRow);
                    } else {
                        sheetData.Append(headerRow);
                        firstAppendedRow = headerRow;
                    }
                }

                for (int sourceRowIndex = 0; sourceRowIndex < rowCount; sourceRowIndex++) {
                    if (canCancel) {
                        ct.ThrowIfCancellationRequested();
                    }

                    Row valueRow;
                    if (flatValues != null && !canCancel) {
                        valueRow = CreateTabularRowSourceValueRow(rowIndex++, columnReferencePrefixes, flatValues, sourceRowIndex * columnCount, columnCount, columnKinds, styleIndexes, objectDateTimeStyleIndex, objectTimeSpanStyleIndex, useDirectStringCells, ref sharedStringIndexes, preserveMissingValues);
                    } else if (flatValues != null) {
                        valueRow = CreateTabularRowSourceValueRow(rowIndex++, columnReferencePrefixes, flatValues, sourceRowIndex * columnCount, columnCount, columnKinds, styleIndexes, objectDateTimeStyleIndex, objectTimeSpanStyleIndex, useDirectStringCells, ref sharedStringIndexes, canCancel, ct, preserveMissingValues);
                    } else if (source.TryGetBufferedRow(sourceRowIndex, out var rowValues) && rowValues != null && !canCancel) {
                        valueRow = CreateTabularRowSourceValueRow(rowIndex++, columnReferencePrefixes, rowValues, 0, columnCount, columnKinds, styleIndexes, objectDateTimeStyleIndex, objectTimeSpanStyleIndex, useDirectStringCells, ref sharedStringIndexes, preserveMissingValues);
                    } else if (rowValues != null) {
                        valueRow = CreateTabularRowSourceValueRow(rowIndex++, columnReferencePrefixes, rowValues, 0, columnCount, columnKinds, styleIndexes, objectDateTimeStyleIndex, objectTimeSpanStyleIndex, useDirectStringCells, ref sharedStringIndexes, canCancel, ct, preserveMissingValues);
                    } else {
                        valueRow = CreateTabularRowSourceValueRow(rowIndex++, columnReferencePrefixes, source, sourceRowIndex, columnKinds, styleIndexes, objectDateTimeStyleIndex, objectTimeSpanStyleIndex, useDirectStringCells, ref sharedStringIndexes, canCancel, ct, preserveMissingValues);
                    }

                    if (pendingRows != null) {
                        pendingRows.Add(valueRow);
                    } else {
                        sheetData.Append(valueRow);
                        firstAppendedRow ??= valueRow;
                    }
                }

                if (pendingRows != null) {
                    foreach (var pendingRow in pendingRows) {
                        sheetData.Append(pendingRow);
                    }
                }
            } catch {
                // The direct path avoids retaining every generated row in a second collection.
                // If the source fails, remove the appended tail to preserve the existing
                // all-or-nothing worksheet contract without paying that steady-state cost.
                OpenXmlElement? current = firstAppendedRow;
                while (current != null) {
                    OpenXmlElement? next = current.NextSibling();
                    current.Remove();
                    current = next;
                }

                throw;
            }

            ClearHeaderCacheForPreparedAppend();
            int lastRow = startRow + rowCount + (includeHeaders ? 1 : 0) - 1;
            int lastColumn = startColumn + columnCount - 1;
            int dimensionMinRow = minExistingRow == int.MaxValue ? startRow : Math.Min(minExistingRow, startRow);
            int dimensionMinColumn = minExistingColumn == int.MaxValue ? startColumn : Math.Min(minExistingColumn, startColumn);
            int dimensionMaxRow = Math.Max(maxExistingRow, lastRow);
            int dimensionMaxColumn = Math.Max(maxExistingColumn, lastColumn);
            SetSheetDimensionReference(dimensionMinRow, dimensionMinColumn, dimensionMaxRow, dimensionMaxColumn);
            _requiresSavePreparation = false;
            return true;
        }

        private static bool TryGetEarlierTabularBounds(
            OfficeXmlNode sheetData, int startRow, out int minRow, out int minColumn, out int maxRow, out int maxColumn) {
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            minRow = minColumn = int.MaxValue;
            maxRow = maxColumn = 0;
            foreach (OfficeXmlNode row in sheetData.Children(spreadsheet, "row")) {
                uint? explicitIndex = ReadLayoutUInt32(row, "r");
                if (!explicitIndex.HasValue) return false;
                int index = checked((int)explicitIndex.Value);
                if (index >= startRow) return false;
                if (index <= 0) continue;

                // Unordered compact rows need the same reference normalization as individual cell reads.
                if (row.SdkElement is ExcelStoredRow stored) NormalizeReadRuleRow(stored);
                foreach (OfficeXmlNode cell in row.Children(spreadsheet, "c")) {
                    string? reference = cell.Attribute("r");
                    if (string.IsNullOrEmpty(reference)) continue;
                    int column = ExcelA1.ParseColumnIndexFromCellReference(reference!);
                    if (column <= 0) continue;

                    minRow = Math.Min(minRow, index);
                    maxRow = Math.Max(maxRow, index);
                    minColumn = Math.Min(minColumn, column);
                    maxColumn = Math.Max(maxColumn, column);
                }
            }
            return true;
        }
    }
}
