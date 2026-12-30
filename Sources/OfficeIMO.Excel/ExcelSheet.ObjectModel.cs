using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;
using System.Globalization;
using OfficeIMO.Spreadsheet;
using System.Text;
using System.Text.RegularExpressions;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        /// <summary>
        /// Returns the cell at a 1-based row and column. The handle is a view over the worksheet and stores no cell
        /// state, so creating one allocates nothing and does not create the cell until a value or style is written.
        /// </summary>
        /// <exception cref="ArgumentOutOfRangeException">The row or column is outside the worksheet.</exception>
        [PowerForge.Fluent.FluentScope]
        public ExcelCell Cell(int row, int column) {
            if (row < 1 || row > ExcelA1.MaxRows) throw new ArgumentOutOfRangeException(nameof(row));
            if (column < 1 || column > ExcelA1.MaxColumns) throw new ArgumentOutOfRangeException(nameof(column));
            return new ExcelCell(this, row, column);
        }

        /// <summary>Returns the cell at an A1 reference on this worksheet, such as <c>B7</c> or <c>$B$7</c>.</summary>
        /// <exception cref="ArgumentException">The reference is not one cell on this worksheet.</exception>
        [PowerForge.Fluent.FluentScope]
        public ExcelCell Cell(string reference) {
            if (string.IsNullOrWhiteSpace(reference)) throw new ArgumentNullException(nameof(reference));
            var syntax = SpreadsheetRangeReference.Parse(reference, SpreadsheetAddressDialect.ExcelA1);
            if (syntax.End != null || !syntax.Start.IsCell || syntax.Start.SheetName != null)
                throw new ArgumentException("Cell reference must identify one cell on the current worksheet.", nameof(reference));
            return Cell(checked((int)syntax.Start.Row!.Value), syntax.Start.Column!.Value);
        }

        /// <summary>
        /// Returns a range by A1 address, such as <c>A1:V1</c>. A single cell reference returns a one-cell range.
        /// </summary>
        [PowerForge.Fluent.FluentScope]
        public ExcelRange Range(string a1Range) => new ExcelRange(this, a1Range);

        /// <summary>Returns the range between two 1-based corner cells.</summary>
        /// <exception cref="ArgumentOutOfRangeException">A corner is outside the worksheet or the corners are reversed.</exception>
        [PowerForge.Fluent.FluentScope]
        public ExcelRange Range(int firstRow, int firstColumn, int lastRow, int lastColumn) =>
            new ExcelRange(this, firstRow, firstColumn, lastRow, lastColumn);

        /// <summary>
        /// Returns a lightweight object wrapper for a table by name, display name, or range.
        /// </summary>
        public ExcelTable Table(string nameOrRange) => new ExcelTable(this, nameOrRange);

        internal ExcelCellData GetCellValueSnapshot(int row, int column) {
            MaterializeDeferredDataSetImportKeepingPendingCells();
            using (EnterCellReadLock()) {
                if (!TryGetPendingCell(row, column, out ExcelBufferedCell pending)) return ReadCellValueSnapshot(row, column);
                if (TryReadPendingCell(pending, out ExcelCellData data)) return data;
            }

            MaterializeDeferredDataSetImportIfNeeded();
            using (EnterCellReadLock()) return ReadCellValueSnapshot(row, column);
        }

        private ExcelCellData ReadCellValueSnapshot(int row, int column) {
            ExcelGridCell? cell = ProbeCell(row, column, out ExcelGridRow? storedRow, out ExcelStoredCell stored);
            return storedRow != null ? GetStoredCellValueSnapshot(stored) : GetCellValueSnapshot(cell);
        }

        /// <summary>Reads a cell as <typeparamref name="T"/> under one read lock: a stored number or text directly, anything else through its snapshot.</summary>
        internal T? GetCellValue<T>(int row, int column) {
            MaterializeDeferredDataSetImportKeepingPendingCells();
            object? value = null;
            bool found;
            using (EnterCellReadLock()) {
                found = !TryGetPendingCell(row, column, out ExcelBufferedCell pending);
                if (found) {
                    if (TryReadCellValue(row, column, out T? stored, out value)) return stored;
                } else {
                    if (typeof(T) == typeof(string) && pending.Kind == ExcelBufferedCellKind.Text) return (T)pending.Reference!;
                    if (TryReadPendingNumber(pending, out double number)) {
                        if (typeof(T) == typeof(double)) return (T)(object)number;
                        if (typeof(T) == typeof(int) && pending.Kind == ExcelBufferedCellKind.Int32) return (T)(object)(int)pending.Bits;
                        value = number;
                        found = true;
                    } else if (TryReadPendingCell(pending, out ExcelCellData data)) {
                        value = data.Value;
                        found = true;
                    }
                }
            }

            if (!found) {
                MaterializeDeferredDataSetImportIfNeeded();
                using (EnterCellReadLock()) {
                    if (TryReadCellValue(row, column, out T? stored, out value)) return stored;
                }
            }

            if (value == null) return default;
            if (value is T typed) return typed;
            return (T?)ConvertCellValue(value, Nullable.GetUnderlyingType(typeof(T)) ?? typeof(T));
        }

        /// <summary>Reads a worksheet cell directly as <typeparamref name="T"/>, or returns false with the value to convert.</summary>
        private bool TryReadCellValue<T>(int row, int column, out T? stored, out object? value) {
            value = null;
            if (TryReadStoredValue(row, column, out stored)) return true;
            // An ISO date cell holds text; its date is converted rather than the text, as the row mapping does.
            value = ExcelTemporalValueConversion.Handles(Nullable.GetUnderlyingType(typeof(T)) ?? typeof(T))
                && TryGetExistingCell(row, column) is { ValueType: ExcelCellValueType.Date } dateCell
                && ExcelIsoDateText.TryParse(dateCell.ValueText, CultureInfo.InvariantCulture, out DateTime date)
                    ? date
                    : ReadCellValueSnapshot(row, column).Value;
            return false;
        }

        private object ConvertCellValue(object value, Type destination) {
            if (ExcelTemporalValueConversion.Handles(destination)) {
                try {
                    return ExcelTemporalValueConversion.Convert(value, destination, _excelDocument.DateSystem, CultureInfo.InvariantCulture,
                        "the requested type", DataMappingErrorValuePolicy.Redact)
                        ?? throw new InvalidCastException($"Empty text cannot be read as {destination.Name}.");
                } catch (DataMappingException exception) {
                    throw new InvalidCastException(exception.Message, exception);
                }
            }
            if (destination == typeof(Guid) && value is string guid) return Guid.Parse(guid);
            if (destination.IsEnum) {
                if (value is string name) return Enum.Parse(destination, name, ignoreCase: true);
                return Enum.ToObject(destination, OfficeDecimalConversion.ChangeType(value, Enum.GetUnderlyingType(destination), CultureInfo.InvariantCulture)!);
            }
            return OfficeDecimalConversion.ChangeType(value, destination, CultureInfo.InvariantCulture)!;
        }

        private ExcelCellData GetCellValueSnapshot(ExcelGridCell? cell) {
            if (cell == null) {
                return new ExcelCellData(ExcelCellDataKind.Blank, null);
            }

            string? cached = ResolveRichValueError(cell, cell.ValueText);
            var type = cell.ValueType;
            if (ExcelWorksheetScan.FindFormula(cell) != null) {
                object? formulaValue = cached;
                if (cached != null) {
                    if (type == ExcelCellValueType.Boolean) {
                        formulaValue = cached == "1" || string.Equals(cached, "true", StringComparison.OrdinalIgnoreCase);
                    } else if (type == ExcelCellValueType.String
                        || type == ExcelCellValueType.SharedString
                        || type == ExcelCellValueType.InlineString) {
                        formulaValue = GetCellText(cell);
                        // Some producers and the binary formats store a text result as an index into the shared strings.
                        if (type == ExcelCellValueType.SharedString) cached = (string)formulaValue;
                    } else if (type != ExcelCellValueType.Error
                        && OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(cached, NumberStyles.Float, CultureInfo.InvariantCulture, out double cachedNumber)) {
                        formulaValue = cachedNumber;
                    }
                }
                return ExcelCellData.ForFormula(formulaValue, type, ExcelWorksheetScan.FindFormula(cell)!.Text, cached);
            }

            if (cell.ValueText == null && cell.InlineString.IsNone) {
                return new ExcelCellData(ExcelCellDataKind.Blank, null);
            }

            if (type == ExcelCellValueType.Boolean) {
                return new ExcelCellData(ExcelCellDataKind.Boolean, cached == "1" || string.Equals(cached, "true", StringComparison.OrdinalIgnoreCase), cachedText: cached);
            }

            if (type == ExcelCellValueType.Error) {
                return new ExcelCellData(ExcelCellDataKind.Error, cached, cachedText: cached);
            }

            string text = GetCellText(cell);
            if (type == ExcelCellValueType.String
                || type == ExcelCellValueType.SharedString
                || type == ExcelCellValueType.InlineString) {
                return new ExcelCellData(ExcelCellDataKind.Text, text, cachedText: text);
            }

            if (OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out double number)) {
                return new ExcelCellData(ExcelCellDataKind.Number, number, cachedText: text);
            }

            return string.IsNullOrEmpty(text)
                ? new ExcelCellData(ExcelCellDataKind.Blank, null)
                : new ExcelCellData(ExcelCellDataKind.Text, text, cachedText: text);
        }

        /// <summary>Reads a date that the cell stores as ISO 8601 text instead of a number.</summary>
        internal bool TryGetIsoDate(int row, int column, out DateTime date, out double serial) {
            date = default;
            serial = 0D;
            using Locking.ReadScope read = EnterCellReadLock();
            return ProbeCell(row, column, out _, out _) is { ValueType: ExcelCellValueType.Date } cell
                && ExcelIsoDateText.TryParseForDisplay(cell.ValueText, _excelDocument.DateSystem, out date, out serial);
        }

        internal string GetCellFormattedText(int row, int column, IFormatProvider? provider) {
            MaterializeDeferredDataSetImportIfNeeded();
            using Locking.ReadScope read = EnterCellReadLock();
            var value = ReadCellValueSnapshot(row, column);
            provider ??= CultureInfo.CurrentCulture;
            ExcelGridCell? cell = ProbeCell(row, column, out ExcelGridRow? storedRow, out ExcelStoredCell stored);
            uint? explicitStyle = cell?.StyleIndex;
            if (storedRow != null) explicitStyle = stored.HasStyle ? stored.Style : (uint?)null;
            uint styleIndex = ResolveDisplayStyleIndex(explicitStyle, storedRow ?? cell?.Row ?? TryGetRowElement(row, column), column);
            OfficeXmlNode stylesheet = ExcelDocument.ReadWorkbookStyles(ExcelPartRef.Workbook(_excelDocument));
            OfficeXmlNode format = ExcelStylesheet.StyleEntry(stylesheet, "cellXfs", "xf", styleIndex);
            uint numberFormatId = format.UInt32Attribute("numFmtId") ?? 0U;
            string? formatCode = stylesheet.Exists ? ExcelStylesheet.NumberFormatCode(stylesheet, numberFormatId) : null;
            if (cell?.ValueType == ExcelCellValueType.Date
                && !string.IsNullOrWhiteSpace(formatCode) && !string.Equals(formatCode, "General", StringComparison.OrdinalIgnoreCase)
                && ExcelIsoDateText.TryParseForDisplay(cell.ValueText, _excelDocument.DateSystem, out DateTime date, out double serial)) {
                return ExcelNumberFormatDisplay.FormatDateTimeText(date, numberFormatId, formatCode!, serial, _excelDocument.DateSystem, provider)
                    ?? cell.ValueText!;
            }
            if (value.Value is double number) {
                string fallback = SpreadsheetNumberFormatDisplay.FormatGeneralValue(number, provider);
                return ExcelNumberFormatDisplay.FormatNumericText(number, numberFormatId,
                    formatCode, fallback, _excelDocument.DateSystem, provider);
            }
            if (value.Value is string text && value.Kind != ExcelCellDataKind.Error
                && cell?.ValueType != ExcelCellValueType.Error) {
                return SpreadsheetNumberFormatDisplay.FormatTextValue(text, formatCode);
            }
            if (value.Value is bool flag) {
                // Excel shows a logical value as TRUE or FALSE whatever its format, as the renderer does
                if (flag) return "TRUE";
                return "FALSE";
            }
            if (value.Value is IFormattable formattable) {
                return formattable.ToString(null, provider) ?? string.Empty;
            }

            return Convert.ToString(value.Value, provider) ?? value.CachedText ?? string.Empty;
        }

        internal void FormatRange(string a1Range, string numberFormat) {
            var (r1, c1, r2, c2) = ExcelA1.ParseRange(a1Range);

            if (!_excelDocument.IsMaterializingDeferredDataSetImport) {
                // A format over exactly one column of a pending direct table's data rows is stored on the
                // table model, so the rows keep their direct save instead of loading into the worksheet.
                if (c1 == c2 && _excelDocument.TrySetDirectTabularSaveCandidateColumnBodyNumberFormat(this, r1, c1, r2, numberFormat, out bool updateWorksheet)) {
                    if (updateWorksheet) WriteLock(() => FormatRangeCore(r1, c1, r2, c2, numberFormat));
                    return;
                }

                WriteLock(() => {
                    StyleCells(r1, c1, r2, c2, ExcelStyleOperation.NumberFormat(numberFormat));
                    ClearHeaderCacheForCellMutation(r1, c1);
                    if (c2 != c1) ClearHeaderCacheForCellMutation(r1, c2);
                });
                return;
            }

            WriteLock(() => FormatRangeCore(r1, c1, r2, c2, numberFormat));
        }

        internal void FillRange(string a1Range, string hexColor) {
            if (string.IsNullOrWhiteSpace(hexColor)) return;
            var (r1, c1, r2, c2) = ExcelA1.ParseRange(a1Range);

            if (!_excelDocument.IsMaterializingDeferredDataSetImport) {
                MaterializeDeferredDataSetImportIfNeeded();
            }

            WriteLock(() => FillRangeCore(r1, c1, r2, c2, hexColor));
        }

        internal void ClearRange(string a1Range, ExcelClearOptions options = ExcelClearOptions.All) {
            var (r1, c1, r2, c2) = ExcelA1.ParseRange(a1Range);
            if (options == ExcelClearOptions.None) {
                return;
            }

            bool clearCellFields = options.HasFlag(ExcelClearOptions.Values)
                || options.HasFlag(ExcelClearOptions.Formulas)
                || options.HasFlag(ExcelClearOptions.Styles);
            if (clearCellFields) {
                MaterializeDeferredDataSetImportIfNeeded();
            }

            WriteLock(() => {
                OfficeXmlNode worksheet = WorksheetMetadataRoot;
                bool worksheetChanged = false;

                if (options.HasFlag(ExcelClearOptions.Values) || options.HasFlag(ExcelClearOptions.Formulas))
                    EnsureDynamicArrayRangeWritable(r1, c1, r2, c2);
                if (options.HasFlag(ExcelClearOptions.Comments) && HasNotesIn(r1, c1, r2, c2)) RequireReadableCommentDrawing();

                if (clearCellFields) {
                    worksheetChanged |= ClearExistingCellFieldsInRange((r1, c1, r2, c2), options);
                }

                if (options.HasFlag(ExcelClearOptions.Comments)) {
                    worksheetChanged |= ClearCommentsInRange(r1, c1, r2, c2);
                }

                if (options.HasFlag(ExcelClearOptions.Hyperlinks)) {
                    worksheetChanged |= ClearHyperlinksInRange(worksheet, (r1, c1, r2, c2));
                }

                if (options.HasFlag(ExcelClearOptions.DataValidations)) {
                    RemoveDataValidationsCore(a1Range);
                }

                if (options.HasFlag(ExcelClearOptions.ConditionalFormatting)) {
                    ClearConditionalFormattingCore(a1Range);
                }

                if (options.HasFlag(ExcelClearOptions.Merges)) {
                    UnmergeRangeCore((r1, c1, r2, c2));
                }

                if (options.HasFlag(ExcelClearOptions.Sparklines)) {
                    worksheetChanged |= ClearSparklinesInRange((r1, c1, r2, c2));
                }

                if (worksheetChanged) {
                    if (options.HasFlag(ExcelClearOptions.Values)
                        || options.HasFlag(ExcelClearOptions.Formulas)) {
                        _excelDocument.MarkFormulaInputMutation();
                    }
                    SaveWorksheetMetadata();
                    ClearHeaderCache();
                }
            });
        }

        private bool ClearExistingCellFieldsInRange((int r1, int c1, int r2, int c2) bounds, ExcelClearOptions options) {
            var sheetData = GetOrCreateSheetData();
            if (sheetData == null) {
                return false;
            }

            bool clearValues = options.HasFlag(ExcelClearOptions.Values);
            bool clearFormulas = options.HasFlag(ExcelClearOptions.Formulas);
            bool clearStyles = options.HasFlag(ExcelClearOptions.Styles);
            bool changed = false;
            HashSet<int>? tableHeaderRows = null;
            if (clearValues && HasTableDefinitions) {
                foreach (ExcelPartRef part in ExcelPartRef.WorksheetForMetadata(this).PartsOfKind(ExcelPartKind.Table)) {
                    OfficeXmlNode table = part.Root;
                    if (table.IsNone || (ReadLayoutUInt32(table, "headerRowCount") ?? 1U) == 0U
                        || !ExcelA1.TryParseRange(table.Attribute("ref") ?? string.Empty,
                            out int top, out int left, out _, out int right)
                        || top < bounds.r1 || top > bounds.r2 || left > bounds.c2 || right < bounds.c1) continue;
                    (tableHeaderRows ??= new HashSet<int>()).Add(top);
                }
            }

            foreach ((ExcelGridCell cell, int rowIndex, int columnIndex) in EnumerateCellsWithEffectiveCoordinates()) {
                if (rowIndex < bounds.r1
                    || rowIndex > bounds.r2
                    || columnIndex < bounds.c1
                    || columnIndex > bounds.c2) {
                    continue;
                }

                // Table labels belong to the retained schema, even when the selected data is cleared.
                bool keepTableLabel = tableHeaderRows?.Contains(rowIndex) == true
                    && TryGetTableHeader(rowIndex, columnIndex, out _, out _);
                if (clearValues && !keepTableLabel && (cell.ValueText != null
                    || cell.ValueType != null
                    || cell.InlineString.Exists
                    || HasCellValueMetadata(cell))) {
                    cell.ValueText = null;
                    cell.ValueType = null;
                    cell.InlineString = default;
                    ClearCellValueMetadata(cell);
                    changed = true;
                }

                if (clearFormulas && ExcelWorksheetScan.FindFormula(cell) != null) {
                    cell.CellFormula = null;
                    changed = true;
                }

                if (clearStyles && cell.StyleIndex != null) {
                    cell.StyleIndex = null;
                    changed = true;
                }
            }

            return changed;
        }
    }
}
