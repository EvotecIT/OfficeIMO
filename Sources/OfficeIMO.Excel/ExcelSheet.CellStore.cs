using System.Globalization;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private bool UsesCellStore => _sheetDataCache?.UsesCompactRows == true;

        /// <summary>
        /// Finds cell markup or a compact value, a stored formula included, without expanding the row: reads share the
        /// read lock, so they leave stored formulas as they are.
        /// </summary>
        private ExcelGridCell? ProbeCell(int row, int column, out ExcelGridRow? storedRow, out ExcelStoredCell stored) {
            stored = default;
            storedRow = TryGetRowElement(row, column);
            if (storedRow?.TryReadStoredCell(column, out stored) == true) return null;

            ExcelGridRow? rowElement = storedRow;
            storedRow = null;
            return rowElement == null ? null : TryGetCellInRow(rowElement, row, column);
        }

        /// <summary>
        /// Reads a stored number as <see cref="double"/> or stored text as <see cref="string"/> the way
        /// <see cref="ExcelCell.GetValue{T}"/> would, without building a snapshot. Returns false for every other cell
        /// and type, which then go through the snapshot.
        /// </summary>
        private bool TryReadStoredValue<T>(int row, int column, out T? value) {
            value = default;
            if (typeof(T) != typeof(double) && typeof(T) != typeof(string)) return false;
            ExcelGridRow? storedRow = TryGetRowElement(row, column);
            if (storedRow == null || !storedRow.TryReadStoredCell(column, out ExcelStoredCell cell) || !cell.HasValue) return false;
            if (typeof(T) == typeof(double) && cell.TryGetNumber(out double stored)
                && cell.Type is ExcelStoredCellType.Absent or ExcelStoredCellType.Number) {
                value = (T)(object)stored;
                return true;
            }
            string cached = cell.Value!;
            if (typeof(T) == typeof(double)) {
                if ((cell.Type != ExcelStoredCellType.Absent && cell.Type != ExcelStoredCellType.Number)
                    || !OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(cached, NumberStyles.Float, CultureInfo.InvariantCulture, out double number)) {
                    return false;
                }
                value = (T)(object)number;
                return true;
            }

            if (cell.Type == ExcelStoredCellType.SharedString) {
                value = (T)(object)(TryGetStoredSharedStringIndex(cell, out int shared)
                    ? BuildCellTextSharedStringSnapshot().Get(shared) ?? string.Empty
                    : string.Empty);
                return true;
            }
            if (cell.IsEscapedText) {
                value = (T)(object)Utilities.ExcelSanitizer.DecodeXString(cached);
                return true;
            }
            return false;
        }

        /// <summary>Reads a stored cell as <see cref="GetCellValueSnapshot(ExcelGridCell?)"/> reads its DOM form.</summary>
        private ExcelCellData GetStoredCellValueSnapshot(in ExcelStoredCell cell) {
            // A stored formula has no cached value, calculate flag or metadata, as its markup form would not.
            if (cell.FormulaText is string formula) return new ExcelCellData(ExcelCellDataKind.Formula, null, formula, null);
            if (!cell.HasValue) return new ExcelCellData(ExcelCellDataKind.Blank, null);
            string cached = cell.Value!;
            switch (cell.Type) {
                case ExcelStoredCellType.Boolean:
                    return new ExcelCellData(ExcelCellDataKind.Boolean, cached == "1" || string.Equals(cached, "true", StringComparison.OrdinalIgnoreCase), cachedText: cached);
                case ExcelStoredCellType.Error:
                    return new ExcelCellData(ExcelCellDataKind.Error, cached, cachedText: cached);
                case ExcelStoredCellType.SharedString:
                    string shared = TryGetStoredSharedStringIndex(cell, out int index)
                        ? BuildCellTextSharedStringSnapshot().Get(index) ?? string.Empty
                        : string.Empty;
                    return new ExcelCellData(ExcelCellDataKind.Text, shared, cachedText: shared);
                case ExcelStoredCellType.String:
                case ExcelStoredCellType.InlineString:
                    string decoded = Utilities.ExcelSanitizer.DecodeXString(cached);
                    return new ExcelCellData(ExcelCellDataKind.Text, decoded, cachedText: decoded);
            }

            if (OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(cached, NumberStyles.Float, CultureInfo.InvariantCulture, out double number)) {
                return new ExcelCellData(ExcelCellDataKind.Number, number, cachedText: cached);
            }

            return cached.Length == 0
                ? new ExcelCellData(ExcelCellDataKind.Blank, null)
                : new ExcelCellData(ExcelCellDataKind.Text, cached, cachedText: cached);
        }

        /// <summary>Reads a stored number or shared-text cell as <see cref="TryResolvePlainNumberCell"/> reads its DOM form.</summary>
        private bool TryResolveStoredPlainNumberCell(in ExcelStoredCell cell, out FormulaArgumentValue value) {
            value = default;
            if (cell.Type == ExcelStoredCellType.Absent || cell.Type == ExcelStoredCellType.Number) {
                if (cell.TryGetNumber(out double stored)) {
                    value = FormulaArgumentValue.FromNumber(stored, sourceCellKind: ExcelCellDataKind.Number);
                    return true;
                }
                string? text = cell.Value;
                if (!OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out double number)) return false;
                value = new FormulaArgumentValue(number, text, sourceCellKind: ExcelCellDataKind.Number);
                return true;
            }
            if (cell.Type != ExcelStoredCellType.SharedString || !TryGetStoredSharedStringIndex(cell, out int index)) return false;
            value = new FormulaArgumentValue(null, BuildCellTextSharedStringSnapshot().Get(index) ?? string.Empty,
                sourceCellKind: ExcelCellDataKind.Text);
            return true;
        }

        /// <summary>The shared-string index a stored cell's value names, read from the number when the cell keeps one.</summary>
        private static bool TryGetStoredSharedStringIndex(in ExcelStoredCell cell, out int index) {
            if (cell.TryGetNumber(out double number) && number >= 0D && number <= int.MaxValue) {
                index = (int)number;
                if (index == number) return true;
            }
            return TryParseCellTextSharedStringIndex(cell.Value, out index);
        }

        /// <summary>
        /// Finds where a plain value for a cell is kept: an existing stored cell, or the place for a new one in a
        /// stored row. Returns false when the cell is a DOM cell or the worksheet does not store cells, and the value
        /// goes through the DOM.
        /// </summary>
        private bool TryGetStoredCellForWrite(int row, int column, out ExcelGridRow storedRow, out int index) {
            storedRow = null!;
            index = -1;
            if (!UsesCellStore) return false;

            EnsureCellPayloadWritable(row, column);
            ExcelWorksheetGrid sheetData = GetOrCreateSheetData();
            ExcelGridRow rowElement = GetOrCreateRowForCell(sheetData, row, out _);
            // A row without a reference keeps its cells as markup, as one read without references does.
            if (!rowElement.HasOrderedCells || !rowElement.HasRowIndexAttribute) return false;

            int found = rowElement.FindCompactCell(column);
            if (found < 0 && TryGetCellInRow(rowElement, row, column) != null) return false;

            storedRow = rowElement;
            index = found;
            return true;
        }

        /// <summary>Gets the style a stored cell keeps when its value changes, or a new cell inherits from its row or column.</summary>
        private uint GetStoredWriteBaseStyle(ExcelGridRow storedRow, int index, int column, out bool hasStyle) {
            if (index >= 0) {
                ref ExcelStoredCell existing = ref storedRow.CompactCellAt(index);
                hasStyle = existing.HasStyle;
                return existing.Style;
            }

            uint styleIndex = ResolveInheritedCellStyle(GetOrCreateSheetData(), storedRow, column);
            hasStyle = styleIndex != 0U;
            return styleIndex;
        }

        // Rows written one after another usually have the same width; a new row starts with room for it.
        private int _storedRowWidthHint = 4;

        /// <summary>
        /// Gives a cell a style without turning it into markup: a stored cell keeps its value or formula, and a cell the
        /// row does not have yet is stored with the style alone. Returns false when the cell has markup or the worksheet
        /// does not store cells.
        /// </summary>
        private bool TryStoreCellStyle(int row, int column, uint styleIndex) {
            if (!UsesCellStore) return false;
            ExcelGridRow storedRow = GetOrCreateRowForCell(GetOrCreateSheetData(), row, out _);
            if (!storedRow.HasOrderedCells || !storedRow.HasRowIndexAttribute) return false;

            int index = storedRow.FindStoredCell(column);
            if (index >= 0) {
                ref ExcelStoredCell stored = ref storedRow.CompactCellAt(index);
                stored = stored.WithStyle(styleIndex, hasStyle: true);
                return true;
            }
            if (TryGetCellInRow(storedRow, row, column) != null) return false;
            SetStoredValue(storedRow, index, new ExcelStoredCell(column, styleIndex, hasStyle: true, ExcelStoredCellType.Absent, null));
            return true;
        }

        private void SetStoredValue(ExcelGridRow storedRow, int index, in ExcelStoredCell cell) {
            if (index >= 0) {
                storedRow.SetCompactCell(index, cell);
                return;
            }
            storedRow.InsertCompactCell(~index, cell, _storedRowWidthHint);
            int count = storedRow.CompactCount;
            if (count > _storedRowWidthHint && count <= 64) _storedRowWidthHint = count;
        }

        /// <summary>
        /// Keeps an authored formula in a stored cell when the cell holds nothing but a style, so the formula needs no
        /// cached value, calculate flag or metadata: the markup route would write the same <c>&lt;c r s&gt;&lt;f&gt;</c>.
        /// </summary>
        private bool TryStoreFormula(int row, int column, string formula) {
            if (!TryGetStoredCellForWrite(row, column, out ExcelGridRow storedRow, out int index)) return false;
            if (index >= 0) {
                ExcelStoredCell existing = storedRow.CompactCellAt(index);
                if (existing.HasValue || existing.Type != ExcelStoredCellType.Absent) return false;
            }
            uint style = GetStoredWriteBaseStyle(storedRow, index, column, out bool hasStyle);
            ExcelStoredCell cell = ExcelStoredCell.Formula(column, style, hasStyle, formula);
            if (index >= 0) {
                storedRow.SetCompactCell(index, cell);
            } else {
                storedRow.InsertCompactCell(~index, cell, _storedRowWidthHint);
                int count = storedRow.CompactCount;
                if (count > _storedRowWidthHint && count <= 64) _storedRowWidthHint = count;
            }
            return true;
        }

        /// <summary>Writes a number given as invariant text, as the DOM route's numeric writers do.</summary>
        private bool TryStoreNumberText(int row, int column, string text) {
            if (!TryGetStoredCellForWrite(row, column, out ExcelGridRow storedRow, out int index)) return false;
            uint style = GetStoredWriteBaseStyle(storedRow, index, column, out bool hasStyle);
            SetStoredValue(storedRow, index, new ExcelStoredCell(column, style, hasStyle, ExcelStoredCellType.Number, text));
            CompleteCellValueMutation(row, column);
            return true;
        }

        /// <summary>Writes a finite number, whose text is <see cref="InvariantNumberText.Get(double)"/> of it.</summary>
        private bool TryStoreNumber(int row, int column, double number) {
            if (!TryGetStoredCellForWrite(row, column, out ExcelGridRow storedRow, out int index)) return false;
            uint style = GetStoredWriteBaseStyle(storedRow, index, column, out bool hasStyle);
            SetStoredValue(storedRow, index, new ExcelStoredCell(column, style, hasStyle, ExcelStoredCellType.Number, number));
            CompleteCellValueMutation(row, column);
            return true;
        }

        /// <summary>Writes a date or time serial with the automatic number format, as the DOM route does.</summary>
        private bool TryStoreTemporal(int row, int column, string text, bool duration) {
            if (!TryGetStoredCellForWrite(row, column, out ExcelGridRow storedRow, out int index)) return false;
            uint baseStyle = GetStoredWriteBaseStyle(storedRow, index, column, out _);
            uint style = GetAutomaticNumberFormatStyleIndex(baseStyle, duration);
            SetStoredValue(storedRow, index, new ExcelStoredCell(column, style, hasStyle: true, ExcelStoredCellType.Number, text));
            CompleteCellValueMutation(row, column);
            return true;
        }

        private bool TryStoreBoolean(int row, int column, bool value) {
            if (!TryGetStoredCellForWrite(row, column, out ExcelGridRow storedRow, out int index)) return false;
            uint style = GetStoredWriteBaseStyle(storedRow, index, column, out bool hasStyle);
            SetStoredValue(storedRow, index, new ExcelStoredCell(column, style, hasStyle, ExcelStoredCellType.Boolean, value ? "1" : "0"));
            CompleteCellValueMutation(row, column);
            return true;
        }

        /// <summary>
        /// Writes non-empty text as a shared string, or as cell text past the shared-string promotion limit, with the
        /// wrap format a line break needs, as <see cref="CellStringValueCore"/> does.
        /// </summary>
        private bool TryStoreText(int row, int column, string text) {
            if (!TryGetStoredCellForWrite(row, column, out ExcelGridRow storedRow, out int index)) return false;
            uint style = GetStoredWriteBaseStyle(storedRow, index, column, out bool hasStyle);
            ExcelStoredCellType type;
            string value;
            bool containsLineBreak;
            if (TryGetCellValueSharedStringIndex(text, out int cachedIndex, out bool cachedLineBreak)) {
                type = ExcelStoredCellType.SharedString;
                value = SharedStringIndexText.Get(cachedIndex);
                containsLineBreak = cachedLineBreak;
            } else if (_excelDocument.TryGetOrAddSharedStringIndexBelowLimit(
                    text,
                    CellValuePlainStringPromotionSharedStringCount,
                    validateNewString: true,
                    out int sharedStringIndex,
                    out bool sharedLineBreak)) {
                AddCellValueSharedStringIndex(text, sharedStringIndex, sharedLineBreak);
                type = ExcelStoredCellType.SharedString;
                value = SharedStringIndexText.Get(sharedStringIndex);
                containsLineBreak = sharedLineBreak;
            } else {
                type = ExcelStoredCellType.String;
                value = Utilities.ExcelSanitizer.EncodeXString(text);
                containsLineBreak = text.IndexOf('\n') >= 0 || text.IndexOf('\r') >= 0;
            }

            if (containsLineBreak) {
                ExcelGridCell scratch = StyleScratchCell(style);
                if (!hasStyle) scratch.StyleIndex = null;
                ApplyWrapText(scratch);
                hasStyle = scratch.StyleIndex != null;
                style = scratch.StyleIndex ?? 0U;
            }

            SetStoredValue(storedRow, index, new ExcelStoredCell(column, style, hasStyle, type, value));
            CompleteCellValueMutation(row, column);
            return true;
        }
    }
}
