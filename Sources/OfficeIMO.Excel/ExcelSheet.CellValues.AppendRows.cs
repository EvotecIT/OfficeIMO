using System.Globalization;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private bool TryApplyPlainCellsByAppendingRows(IReadOnlyList<(int Row, int Column, object Value)> source, CancellationToken ct) {
            bool applied = false;
            System.Threading.ReaderWriterLockSlim? lck = _excelDocument._lock;
            if (lck == null) {
                try { lck = _excelDocument.EnsureLock(); } catch { lck = null; }
            }

            Locking.ExecuteWrite(lck, () => {
                MaterializeConcurrentPendingDirectCellValues(ct);
                applied = TryApplyPlainCellsByAppendingRowsCore(source, ct);
            });
            return applied;
        }

        private bool TryApplyPlainCellsByAppendingRowsCore(IReadOnlyList<(int Row, int Column, object Value)> source, CancellationToken ct) {
            if (!TryGetPlainAppendLayout(source, out int firstRow, out int minColumn, out int maxColumn)) {
                return false;
            }

            var sheetData = GetOrCreateSheetData();
            int minExistingRow = int.MaxValue;
            int minExistingColumn = int.MaxValue;
            int maxExistingRow = 0;
            int maxExistingColumn = 0;
            foreach (var existingRow in sheetData.Rows) {
                if (existingRow.RowIndex == null) {
                    return false;
                }

                if (existingRow.RowIndex != null && existingRow.RowIndex.Value >= (uint)firstRow) {
                    return false;
                }

                if (!RowHasCells(existingRow)) {
                    continue;
                }

                int existingRowIndex = checked((int)(existingRow.RowIndex ?? 0U));
                if (existingRowIndex <= 0) {
                    continue;
                }

                NormalizeReadRuleRow(existingRow);

                if (existingRow.CompactCount != 0) {
                    minExistingRow = Math.Min(minExistingRow, existingRowIndex);
                    maxExistingRow = Math.Max(maxExistingRow, existingRowIndex);
                    minExistingColumn = Math.Min(minExistingColumn, existingRow.CompactCellAt(0).Column);
                    maxExistingColumn = Math.Max(maxExistingColumn, existingRow.CompactCellAt(existingRow.CompactCount - 1).Column);
                }
                foreach (ExcelGridCell existingCell in existingRow.MarkupCells) {
                    int existingColumnIndex = ExcelA1.ParseColumnIndexFromCellReference(existingCell.Reference ?? string.Empty);
                    if (existingColumnIndex <= 0) {
                        continue;
                    }

                    if (existingRowIndex < minExistingRow) minExistingRow = existingRowIndex;
                    if (existingRowIndex > maxExistingRow) maxExistingRow = existingRowIndex;
                    if (existingColumnIndex < minExistingColumn) minExistingColumn = existingColumnIndex;
                    if (existingColumnIndex > maxExistingColumn) maxExistingColumn = existingColumnIndex;
                }
            }

            var columnNames = new string[maxColumn + 1];
            for (int column = 1; column <= maxColumn; column++) {
                columnNames[column] = GetColumnName(column);
            }

            Dictionary<string, int>? sharedStringIndexes = null;
            bool useDirectStringCells = source.Count >= 4096 && maxColumn > 1;
            List<ExcelGridRow> pendingRows = new List<ExcelGridRow>();
            ExcelGridRow? row = null;
            int rowIndex = 0;
            string rowReference = string.Empty;
            bool canCancel = ct.CanBeCanceled;

            for (int i = 0; i < source.Count; i++) {
                if (canCancel) {
                    ct.ThrowIfCancellationRequested();
                }

                var item = source[i];

                if (item.Row != rowIndex) {
                    if (row != null) {
                        pendingRows.Add(row);
                    }

                    rowIndex = item.Row;
                    rowReference = InvariantNumberText.Get(rowIndex);
                    row = new ExcelGridRow { RowIndex = (uint)rowIndex };
                }

                var (cellValue, cellType) = CoercePlainAppendValue(item.Value, ref sharedStringIndexes, useDirectStringCells);
                string? typeToken = cellType == ExcelCellValueType.Number ? null : cellType.ToOpenXmlToken();
                if (sheetData.UsesCompactRows && ExcelStoredCell.TryGetType(typeToken, out ExcelStoredCellType storedType)) {
                    row!.InsertCompactCell(row.CompactCount, new ExcelStoredCell(item.Column, 0U, false, storedType, cellValue),
                        _storedRowWidthHint);
                } else {
                    AppendTabularCell(row!, columnNames[item.Column] + rowReference, cellValue, cellType);
                }
            }

            if (row != null) {
                pendingRows.Add(row);
            }

            foreach (var pendingRow in pendingRows) {
                sheetData.Append(pendingRow);
            }

            ClearHeaderCacheForPreparedAppend();
            int lastRow = source[source.Count - 1].Row;
            int dimensionMinRow = minExistingRow == int.MaxValue ? firstRow : Math.Min(minExistingRow, firstRow);
            int dimensionMinColumn = minExistingColumn == int.MaxValue ? minColumn : Math.Min(minExistingColumn, minColumn);
            int dimensionMaxRow = Math.Max(maxExistingRow, lastRow);
            int dimensionMaxColumn = Math.Max(maxExistingColumn, maxColumn);
            SetSheetDimensionReference(dimensionMinRow, dimensionMinColumn, dimensionMaxRow, dimensionMaxColumn);
            _requiresSavePreparation = false;
            return true;
        }

        private void ClearHeaderCacheForPreparedAppend() {
            _hasWorksheetMutations = true;
            _excelDocument.MarkPackageDirty();
            ClearCellTextSharedStringCache();
            lock (_headerMapLock) {
                _headerMapCache = null;
                _headerMapSourceA1 = null;
            }
        }

        private bool TryGetPlainAppendLayout(
            IReadOnlyList<(int Row, int Column, object Value)> source,
            out int firstRow,
            out int minColumn,
            out int maxColumn) {
            firstRow = source[0].Row;
            minColumn = int.MaxValue;
            maxColumn = 0;
            int currentRow = 0;
            int currentColumn = 0;

            for (int i = 0; i < source.Count; i++) {
                var item = source[i];
                if (item.Row <= 0 || item.Column <= 0 || item.Column > ExcelA1.MaxColumns || item.Row < currentRow) {
                    return false;
                }

                if (!CanAppendPlainValueDirectly(item.Value)) {
                    return false;
                }

                if (item.Row != currentRow) {
                    currentRow = item.Row;
                    currentColumn = 0;
                }

                if (item.Column <= currentColumn) {
                    return false;
                }

                currentColumn = item.Column;
                if (item.Column < minColumn) {
                    minColumn = item.Column;
                }

                if (item.Column > maxColumn) {
                    maxColumn = item.Column;
                }
            }

            if (minColumn == int.MaxValue) {
                minColumn = 1;
            }

            return true;
        }

        private void SetSheetDimensionReference(int minRow, int minColumn, int maxRow, int maxColumn) {
            string start = ExcelA1.CellReference(minRow, minColumn);
            string end = ExcelA1.CellReference(maxRow, maxColumn);
            SetSheetDimensionReference(start == end ? start : start + ":" + end);
        }

        private static bool CanAppendPlainValueDirectly(object? value) {
            switch (value) {
                case null:
                case DBNull:
                case double:
                case float:
                case decimal:
                case int:
                case long:
                case bool:
                case uint:
                case ulong:
                case ushort:
                case byte:
                case sbyte:
                case short:
                case Guid:
                case Enum:
                case char:
                case Uri:
                    return true;
                case string text:
                    if (text.IndexOf('\r') >= 0 || text.IndexOf('\n') >= 0) {
                        return false;
                    }

                    CoerceValueHelper.ValidateSharedStringLength(text, nameof(value));
                    return true;
                default:
                    return false;
            }
        }

        private (string cellValue, ExcelCellValueType cellType) CoercePlainAppendValue(
            object? value,
            ref Dictionary<string, int>? sharedStringIndexes,
            bool useDirectStringCells) {
            if (CoerceValueHelper.TryGetWideNumberText(value, out string wideNumberText)) {
                value = wideNumberText;
            }

            (string cellValue, ExcelCellValueType cellType) = value switch {
                null => CoerceValueHelper.HandleEmptyString(),
                DBNull => CoerceValueHelper.HandleEmptyString(),
                string text when text.Length == 0 => CoerceValueHelper.HandleEmptyString(),
                string text => useDirectStringCells
                    ? (CreatePrevalidatedPlainAppendStringValue(text), ExcelCellValueType.String)
                    : (CreatePlainAppendSharedStringValue(text, ref sharedStringIndexes), ExcelCellValueType.SharedString),
                double number => CoerceValueHelper.HandleNumber(number),
                float number => CoerceValueHelper.HandleNumber((double)number),
                decimal number => CoerceValueHelper.HandleDecimal(number),
                int number => CoerceValueHelper.HandleSignedInteger(number),
                long number => CoerceValueHelper.HandleSignedInteger(number),
                bool flag => CoerceValueHelper.HandleBoolean(flag),
                uint number => CoerceValueHelper.HandleUnsignedInteger(number),
                ulong number => CoerceValueHelper.HandleUnsignedInteger(number),
                ushort number => CoerceValueHelper.HandleUnsignedInteger(number),
                byte number => CoerceValueHelper.HandleUnsignedInteger(number),
                sbyte number => CoerceValueHelper.HandleSignedInteger(number),
                short number => CoerceValueHelper.HandleSignedInteger(number),
                Guid guid => useDirectStringCells
                    ? (CreatePlainAppendStringValue(guid.ToString()), ExcelCellValueType.String)
                    : (CreatePlainAppendSharedStringValue(guid.ToString(), ref sharedStringIndexes), ExcelCellValueType.SharedString),
                Enum enumValue => useDirectStringCells
                    ? (CreatePlainAppendStringValue(enumValue.ToString()), ExcelCellValueType.String)
                    : (CreatePlainAppendSharedStringValue(enumValue.ToString(), ref sharedStringIndexes), ExcelCellValueType.SharedString),
                char character => useDirectStringCells
                    ? (CreatePlainAppendStringValue(character.ToString()), ExcelCellValueType.String)
                    : (CreatePlainAppendSharedStringValue(character.ToString(), ref sharedStringIndexes), ExcelCellValueType.SharedString),
                Uri uri => useDirectStringCells
                    ? (CreatePlainAppendStringValue(uri.ToString()), ExcelCellValueType.String)
                    : (CreatePlainAppendSharedStringValue(uri.ToString(), ref sharedStringIndexes), ExcelCellValueType.SharedString),
                _ => throw new InvalidOperationException("Unsupported direct append value.")
            };

            return (cellValue, cellType);
        }

        private static string CreatePlainAppendStringValue(string text) {
            CoerceValueHelper.ValidateSharedStringLength(text, nameof(text));
            return Utilities.ExcelSanitizer.EncodeXString(Utilities.ExcelSanitizer.SanitizeString(text));
        }

        private static string CreatePrevalidatedPlainAppendStringValue(string text) {
            return Utilities.ExcelSanitizer.EncodeXString(Utilities.ExcelSanitizer.SanitizeString(text));
        }

        private string CreatePlainAppendSharedStringValue(string text, ref Dictionary<string, int>? sharedStringIndexes) {
            string sanitized = Utilities.ExcelSanitizer.SanitizeString(text);
            sharedStringIndexes ??= new Dictionary<string, int>(StringComparer.Ordinal);
            if (!sharedStringIndexes.TryGetValue(sanitized, out int index)) {
                index = _excelDocument.GetSharedStringIndex(sanitized);
                sharedStringIndexes[sanitized] = index;
            }

            return SharedStringIndexText.Get(index);
        }
    }
}
