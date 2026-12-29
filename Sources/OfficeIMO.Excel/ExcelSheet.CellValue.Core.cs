using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;
using System.Globalization;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {

        private readonly struct CellValueSharedStringIndexCacheEntry {
            internal CellValueSharedStringIndexCacheEntry(int index, bool containsLineBreak) {
                Index = index;
                ContainsLineBreak = containsLineBreak;
            }

            internal int Index { get; }

            internal bool ContainsLineBreak { get; }
        }

        /// <summary>The error Excel shows for a number it cannot represent, used for NaN and infinities.</summary>
        internal const string NonFiniteNumberErrorText = "#NUM!";

        private void CellValueCoreNoMaterialize(int row, int column, object? value) {
            // Materialization replays physical cells already admitted to the buffer.
            if (!_materializingPendingCellValueDirectSaveBuffer && !_excelDocument.IsMaterializingDeferredDataSetImport
                && TrySetTableHeaderValue(row, column, value)) return;
            if (value == null || value == DBNull.Value) {
                var blank = GetWritableValueCell(row, column);
                ClearCellValueMetadata(blank);
                blank.CellFormula = null;
                blank.ValueText = null;
                blank.ValueType = null;
                ExcelWorksheetScan.RemoveInlineString(blank);
                CompleteCellValueMutation(row, column);
                return;
            }

            switch (value) {
                case string text:
                    CellStringValueCore(row, column, text);
                    return;
                case double number:
                    CellDoubleValueCore(row, column, number);
                    return;
                case float number:
                    CellDoubleValueCore(row, column, (double)number);
                    return;
                case decimal number:
                    CellDecimalValueCore(row, column, number);
                    return;
                case int number:
                    CellNumberTextValueCore(row, column, InvariantNumberText.Get(number));
                    return;
                case long number:
                    CellIntegerValueCore(row, column, InvariantNumberText.Get(number), ExcelExactNumber.FitsNumberCell(number));
                    return;
                case short number:
                    CellNumberTextValueCore(row, column, InvariantNumberText.Get(number));
                    return;
                case uint number:
                    CellNumberTextValueCore(row, column, InvariantNumberText.Get(number));
                    return;
                case ulong number:
                    CellIntegerValueCore(row, column, InvariantNumberText.Get(number), ExcelExactNumber.FitsNumberCell(number));
                    return;
                case ushort number:
                    CellNumberTextValueCore(row, column, InvariantNumberText.Get(number));
                    return;
                case byte number:
                    CellNumberTextValueCore(row, column, InvariantNumberText.Get(number));
                    return;
                case sbyte number:
                    CellNumberTextValueCore(row, column, InvariantNumberText.Get(number));
                    return;
                case bool boolean:
                    CellBooleanValueCore(row, column, boolean);
                    return;
                case DateTime dateTime:
                    CellDateTimeValueCore(row, column, dateTime);
                    return;
                case DateTimeOffset dateTimeOffset:
                    CellDateTimeOffsetValueCore(row, column, dateTimeOffset);
                    return;
#if NET6_0_OR_GREATER
                case DateOnly dateOnly:
                    CellDateOnlyValueCore(row, column, dateOnly);
                    return;
                case TimeOnly timeOnly:
                    CellTimeOnlyValueCore(row, column, timeOnly);
                    return;
#endif
                case TimeSpan timeSpan:
                    CellTimeSpanValueCore(row, column, timeSpan);
                    return;
            }

            var (cellValue, dataType) = CoerceForCell(value);

            var cell = GetWritableValueCell(row, column);
            ClearCellValueMetadata(cell);
            ExcelWorksheetScan.SetValueText(cell, cellValue);
            cell.ValueType = dataType;
            ApplyAutomaticCellFormatting(cell, value, dataType == ExcelCellValueType.Number);
            CompleteCellValueMutation(row, column);
        }

        private void CellStringValueCore(int row, int column, string? value) {
            if (string.IsNullOrEmpty(value)) {
                CellEmptyStringValueCore(row, column);
                return;
            }

            CoerceValueHelper.ValidateSharedStringLength(value!, nameof(value));
            if (TryStoreText(row, column, value!)) return;
            var cell = GetWritableValueCell(row, column);
            ClearCellValueMetadata(cell);
            string text = value!;
            if (TryGetCellValueSharedStringIndex(text, out int cachedSharedStringIndex, out bool cachedContainsLineBreak)) {
                SetExistingCellSharedStringValue(cell, cachedSharedStringIndex, cachedContainsLineBreak);
            } else if (_excelDocument.TryGetOrAddSharedStringIndexBelowLimit(
                    text,
                    CellValuePlainStringPromotionSharedStringCount,
                    validateNewString: true,
                    out int sharedStringIndex,
                    out bool containsLineBreak)) {
                AddCellValueSharedStringIndex(text, sharedStringIndex, containsLineBreak);
                SetExistingCellSharedStringValue(cell, sharedStringIndex, containsLineBreak);
            } else {
                SetExistingCellPlainStringValue(cell, text);
            }

            CompleteCellValueMutation(row, column);
        }

        private bool TryGetCellValueSharedStringIndex(string text, out int index, out bool containsLineBreak) {
            OfficeXmlNode table = ExcelPartRef.Workbook(_excelDocument).WorkbookSharedStrings.Root;
            if (_cellValueSharedStringIndexCache != null && _cellValueSharedStringTable != table) {
                _cellValueSharedStringTable = default;
                _cellValueSharedStringIndexCache = null;
            }
            if (_cellValueSharedStringIndexCache != null
                && _cellValueSharedStringIndexCache.TryGetValue(text, out CellValueSharedStringIndexCacheEntry entry)) {
                index = entry.Index;
                containsLineBreak = entry.ContainsLineBreak;
                return true;
            }

            index = -1;
            containsLineBreak = false;
            return false;
        }

        private void AddCellValueSharedStringIndex(string text, int index, bool containsLineBreak) {
            OfficeXmlNode table = ExcelPartRef.Workbook(_excelDocument).WorkbookSharedStrings.Root;
            if (table.IsNone) return;
            _cellValueSharedStringTable = table;
            var cache = _cellValueSharedStringIndexCache;
            if (cache == null) {
                cache = new Dictionary<string, CellValueSharedStringIndexCacheEntry>(StringComparer.Ordinal);
                _cellValueSharedStringIndexCache = cache;
            } else if (cache.Count >= CellValueSharedStringIndexCacheLimit) {
                return;
            }

            cache[text] = new CellValueSharedStringIndexCacheEntry(index, containsLineBreak);
        }

        private void CellEmptyStringValueCore(int row, int column) {
            var cell = GetWritableValueCell(row, column);
            ClearCellValueMetadata(cell);
            ExcelWorksheetScan.SetValueText(cell, string.Empty);
            cell.ValueType = ExcelCellValueType.String;
            CompleteCellValueMutation(row, column);
        }

        private void SetExistingCellSharedStringValue(ExcelGridCell cell, string value, int sharedStringIndex) {
            SetExistingCellSharedStringValue(cell, sharedStringIndex, value.IndexOf('\n') >= 0 || value.IndexOf('\r') >= 0);
        }

        private void SetExistingCellSharedStringValue(ExcelGridCell cell, int sharedStringIndex, bool containsLineBreak) {
            ExcelWorksheetScan.SetValueText(cell, SharedStringIndexText.Get(sharedStringIndex));
            cell.ValueType = ExcelCellValueType.SharedString;
            if (containsLineBreak) {
                ApplyWrapText(cell);
            }
        }

        private void SetExistingCellPlainStringValue(ExcelGridCell cell, string value) {
            CoerceValueHelper.ValidateSharedStringLength(value, nameof(value));
            ExcelWorksheetScan.SetValueText(cell, Utilities.ExcelSanitizer.EncodeXString(value));
            cell.ValueType = ExcelCellValueType.String;
            if (value.IndexOf('\n') >= 0 || value.IndexOf('\r') >= 0) {
                ApplyWrapText(cell);
            }
        }

        private void CellDoubleValueCore(int row, int column, double value) {
            if (double.IsNaN(value) || double.IsInfinity(value)) {
                // Excel has no NaN or infinite cell value; it shows #NUM! for such a result.
                var errorCell = GetWritableValueCell(row, column);
                ClearCellValueMetadata(errorCell);
                ExcelWorksheetScan.SetValueText(errorCell, NonFiniteNumberErrorText);
                errorCell.ValueType = ExcelCellValueType.Error;
                CompleteCellValueMutation(row, column);
                return;
            }

            if (TryStoreNumber(row, column, value)) return;
            var cell = GetWritableValueCell(row, column);
            ClearCellValueMetadata(cell);
            ExcelWorksheetScan.SetValueText(cell, InvariantNumberText.Get(value));
            cell.ValueType = ExcelCellValueType.Number;
            CompleteCellValueMutation(row, column);
        }

        private void CellDecimalValueCore(int row, int column, decimal value) {
            string text = value.ToString(CultureInfo.InvariantCulture);
            if (!ExcelExactNumber.FitsNumberCell(value)) {
                // Excel keeps 15 significant digits; text keeps the exact value.
                CellStringValueCore(row, column, text);
                return;
            }

            if (TryStoreNumberText(row, column, text)) return;
            var cell = GetWritableValueCell(row, column);
            ClearCellValueMetadata(cell);
            ExcelWorksheetScan.SetValueText(cell, text);
            cell.ValueType = ExcelCellValueType.Number;
            CompleteCellValueMutation(row, column);
        }

        private void CellIntegerValueCore(int row, int column, string text, bool fitsNumberCell) {
            if (fitsNumberCell) CellNumberTextValueCore(row, column, text);
            else CellStringValueCore(row, column, text);
        }

        private void CellNumberTextValueCore(int row, int column, string text) {
            if (TryStoreNumberText(row, column, text)) return;
            var cell = GetWritableValueCell(row, column);
            ClearCellValueMetadata(cell);
            ExcelWorksheetScan.SetValueText(cell, text);
            cell.ValueType = ExcelCellValueType.Number;
            CompleteCellValueMutation(row, column);
        }

        private void CellBooleanValueCore(int row, int column, bool value) {
            if (TryStoreBoolean(row, column, value)) return;
            var cell = GetWritableValueCell(row, column);
            ClearCellValueMetadata(cell);
            ExcelWorksheetScan.SetValueText(cell, value ? "1" : "0");
            cell.ValueType = ExcelCellValueType.Boolean;
            CompleteCellValueMutation(row, column);
        }

        private void CellDateTimeValueCore(int row, int column, DateTime value) {
            double serial = ExcelDateSystemConverter.ToSerial(value, _excelDocument.DateSystem);
            string text = InvariantNumberText.Get(serial);
            if (TryStoreTemporal(row, column, text, duration: false)) return;
            var cell = GetWritableValueCell(row, column);
            ClearCellValueMetadata(cell);
            uint baseStyleIndex = cell.StyleIndex ?? 0U;
            ExcelWorksheetScan.SetValueText(cell, text);
            cell.ValueType = ExcelCellValueType.Number;
            cell.StyleIndex = GetAutomaticNumberFormatStyleIndex(baseStyleIndex, duration: false);
            CompleteCellValueMutation(row, column);
        }

        private DateTime ConvertDateTimeOffsetForCell(DateTimeOffset value) {
            try {
                return _excelDocument.DateTimeOffsetWriteStrategy(value);
            } catch (Exception ex) {
                throw new InvalidOperationException("The configured DateTimeOffset write strategy threw an exception.", ex);
            }
        }

        private bool WritesDateTimeOffsetAsText => _excelDocument.DateTimeOffsetWriteMode == ExcelDateTimeOffsetWriteMode.Text;

        private void CellDateTimeOffsetValueCore(int row, int column, DateTimeOffset value) {
            if (WritesDateTimeOffsetAsText) {
                CellStringValueCore(row, column, CoerceValueHelper.FormatDateTimeOffsetText(value));
                return;
            }

            CellDateTimeOffsetValueCore(row, column, value, ConvertDateTimeOffsetForCell(value));
        }

        private void CellDateTimeOffsetValueCore(int row, int column, DateTimeOffset value, DateTime converted) {
            string? numericText = null;
            if (value.UtcDateTime >= CellValueExcelMinimumSupportedDate) {
                try {
                    double serial = ExcelDateSystemConverter.ToSerial(converted, _excelDocument.DateSystem);
                    numericText = InvariantNumberText.Get(serial);
                } catch (ArgumentException) {
                    // Fall back to ISO text below for values Excel cannot represent numerically.
                } catch (OverflowException) {
                    // Fall back to ISO text below for values Excel cannot represent numerically.
                }
            }

            if (numericText != null) {
                var numericCell = GetWritableValueCell(row, column);
                ClearCellValueMetadata(numericCell);
                ExcelWorksheetScan.SetValueText(numericCell, numericText);
                numericCell.ValueType = ExcelCellValueType.Number;

                uint baseStyleIndex = numericCell.StyleIndex ?? 0U;
                numericCell.StyleIndex = GetAutomaticNumberFormatStyleIndex(baseStyleIndex, duration: false);

                CompleteCellValueMutation(row, column);
                return;
            }

            string fallbackText = CoerceValueHelper.FormatDateTimeOffsetText(value);
            int sharedStringIndex = _excelDocument.GetSharedStringIndex(fallbackText, validateNewString: true, out bool containsLineBreak);
            var fallbackCell = GetWritableValueCell(row, column);
            ClearCellValueMetadata(fallbackCell);
            SetExistingCellSharedStringValue(fallbackCell, sharedStringIndex, containsLineBreak);
            CompleteCellValueMutation(row, column);
        }

#if NET6_0_OR_GREATER
        private void CellDateOnlyValueCore(int row, int column, DateOnly value) {
            string text = InvariantNumberText.Get(ExcelDateSystemConverter.ToSerial(
                value.ToDateTime(TimeOnly.MinValue),
                _excelDocument.DateSystem));
            var cell = GetWritableValueCell(row, column);
            ClearCellValueMetadata(cell);
            uint baseStyleIndex = cell.StyleIndex ?? 0U;
            ExcelWorksheetScan.SetValueText(cell, text);
            cell.ValueType = ExcelCellValueType.Number;
            cell.StyleIndex = GetAutomaticNumberFormatStyleIndex(baseStyleIndex, duration: false);
            CompleteCellValueMutation(row, column);
        }

        private void CellTimeOnlyValueCore(int row, int column, TimeOnly value) {
            string text = InvariantNumberText.Get(ExcelDateSystemConverter.ToSerial(value.ToTimeSpan()));
            var cell = GetWritableValueCell(row, column);
            ClearCellValueMetadata(cell);
            uint baseStyleIndex = cell.StyleIndex ?? 0U;
            ExcelWorksheetScan.SetValueText(cell, text);
            cell.ValueType = ExcelCellValueType.Number;
            cell.StyleIndex = GetAutomaticNumberFormatStyleIndex(baseStyleIndex, duration: true);
            CompleteCellValueMutation(row, column);
        }
#endif

        // Kept, so that writing many formulas doesn't create it for each.
        private Func<string, string?> DefinedNameText => _definedNameText ??= name => _excelDocument.GetNamedRangeText(name, this);
        private Func<string, string?>? _definedNameText;

        private void CellFormulaCore(int row, int column, string formula) {
            var safe = Utilities.ExcelSanitizer.SanitizeFormula(formula, qualifyArrayFunctions: true, document: _excelDocument, definedName: DefinedNameText);
            bool retainsCachedValue = false;
            if (!TryStoreFormula(row, column, safe)) {
                ExcelGridCell cell = GetWritableValueCell(row, column);
                retainsCachedValue = cell.ValueText != null;
                ClearCellValueMetadata(cell);
                ExcelWorksheetScan.ClearInlineText(cell);
                // Excel formulas in XML should not start with '=' and must not include illegal control characters
                // Build the formula element in the cell's own markup rather than importing a separately built one.
                cell.CellFormula?.Remove();
                var cellFormula = new ExcelGridFormula(cell.GetOrCreateFormula()) { Cell = cell, Text = safe };
                if (retainsCachedValue) {
                    cellFormula.CalculateCell = true;
                }
            }
            _excelDocument.MarkFormulaAuthored(AuthoredFormulaWorksheetUri(), row, column, retainsCachedValue);
            ClearHeaderCacheForCellMutation(row, column);
        }

        private Uri? _authoredFormulaWorksheetUri;

        /// <summary>The worksheet part's address, made once for as long as the part keeps its name.</summary>
        private Uri AuthoredFormulaWorksheetUri() {
            string name = ExcelPartRef.WorksheetForMetadata(this).Name;
            Uri? uri = _authoredFormulaWorksheetUri;
            if (uri == null || !string.Equals(uri.OriginalString, name, StringComparison.Ordinal)) {
                _authoredFormulaWorksheetUri = uri = ExcelPartRef.WorksheetForMetadata(this).Uri;
            }
            return uri;
        }

        private void CellTimeSpanValueCore(int row, int column, TimeSpan value) {
            double serial = ExcelDateSystemConverter.ToSerial(value);
            string text = InvariantNumberText.Get(serial);
            if (TryStoreTemporal(row, column, text, duration: true)) return;
            var cell = GetWritableValueCell(row, column);
            ClearCellValueMetadata(cell);
            uint baseStyleIndex = cell.StyleIndex ?? 0U;
            ExcelWorksheetScan.SetValueText(cell, text);
            cell.ValueType = ExcelCellValueType.Number;
            cell.StyleIndex = GetAutomaticNumberFormatStyleIndex(baseStyleIndex, duration: true);
            CompleteCellValueMutation(row, column);
        }

        private void CompleteCellValueMutation(int row, int column) {
            _excelDocument.MarkFormulaInputMutation();
            ClearHeaderCacheForCellMutation(row, column);
        }

        // Core coercion logic shared between sequential and parallel operations
        private (string cellValue, ExcelCellValueType dataType) CoerceForCell(object? value) {
            var dateTimeOffsetStrategy = _excelDocument.EffectiveDateTimeOffsetWriteStrategy;
            return CoerceValueHelper.Coerce(
                value,
                s => {
                    int idx = _excelDocument.GetSharedStringIndex(s);
                    return SharedStringIndexText.Get(idx);
                },
                dateTimeOffsetStrategy,
                _excelDocument.DateSystem);
        }
    }
}

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        /// <summary>
        /// Applies deferred defined-name formula marks. It runs from package access, which may already hold the
        /// document lock, so it marks the cells without taking it.
        /// </summary>
        /// <summary>
        /// Defers formula marks owed by defined-name edits around a literal value write. A sheet with tables, or one whose
        /// worksheet is not loaded, keeps the immediate marks: a header write can regenerate totals formulas.
        /// </summary>
        private ExcelDocument.DefinedNameFormulaMarkDeferral DeferDefinedNameFormulaMarksForValueWrite() {
            if (!_excelDocument.HasPendingDefinedNameFormulaMarks) return default;
            // Read through the unguarded field: the guarded one would apply the marks this defers.
            ExcelPartRef part = BoundWorksheetMetadataPart;
            if (!part.IsRootLoaded) return default;
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            OfficeXmlNode worksheet = part.Root;
            if (!worksheet.Is(spreadsheet, "worksheet") || worksheet.Child(spreadsheet, "tableParts").Exists) return default;
            return _excelDocument.DeferDefinedNameFormulaMarks();
        }

        /// <summary>Writes an imported formula with an explicit text result using the OOXML formula-string representation.</summary>
        internal void CellFormulaWithTextCache(int row, int column,
            string formula, string cachedText) {
            ArgumentNullException.ThrowIfNull(formula);
            ArgumentNullException.ThrowIfNull(cachedText);
            CoerceValueHelper.ValidateSharedStringLength(cachedText, nameof(cachedText));
            string safeFormula = Utilities.ExcelSanitizer.SanitizeFormula(formula);
            WriteLock(() => {
                MaterializePendingDirectCellValues();
                MaterializeDeferredDataSetImportIfNeeded();
                ExcelGridCell cell = GetWritableValueCell(row, column);
                ClearCellValueMetadata(cell);
                SetExistingCellPlainStringValue(cell, cachedText);
                CompleteCellValueMutation(row, column);
                CellFormulaCore(row, column, safeFormula);
            });
        }

        /// <summary>
        /// Sets a shared-free array formula over a range. The top-left cell owns the formula metadata.
        /// </summary>
        public void SetArrayFormula(string a1Range, string formula) => SetArrayFormulaCore(a1Range, formula, dynamic: false);

        /// <summary>
        /// Authors a dynamic array at one anchor cell. Calculation determines its bounded spill range.
        /// </summary>
        public void SetDynamicArrayFormula(string a1Cell, string formula) {
            var (row, column) = ExcelA1.ParseCellRef(a1Cell);
            if (row < 1 || row > ExcelA1.MaxRows || column < 1 || column > ExcelA1.MaxColumns)
                throw new ArgumentOutOfRangeException(nameof(a1Cell));
            string anchor = ExcelA1.CellReference(row, column);
            SetArrayFormulaCore(anchor + ":" + anchor, formula, dynamic: true);
        }

        private void SetArrayFormulaCore(string a1Range, string formula, bool dynamic, bool replaceAnchor = false) {
            if (string.IsNullOrWhiteSpace(formula)) throw new ArgumentNullException(nameof(formula));
            string safeFormula = Utilities.ExcelSanitizer.SanitizeFormula(formula, qualifyArrayFunctions: true, document: _excelDocument, definedName: DefinedNameText);
            var (r1, c1, r2, c2) = ExcelA1.ParseRange(a1Range);
            WriteLock(() => {
                MaterializePendingDirectCellValues();
                MaterializeDeferredDataSetImportIfNeeded();
                EnsureTableHeaderFormulaRangeWritable(r1, c1, r2, c2);
                bool replace = false;
                foreach (var cell in ExcelWorksheetScan.FormulaCells(GetOrCreateSheetData()).Where(c => ExcelWorksheetScan.FindFormula(c)?.FormulaType == ExcelFormulaKind.Array).ToList()) {
                    string? reference = ExcelWorksheetScan.FindFormula(cell)?.Reference;
                    if (!string.IsNullOrWhiteSpace(reference)
                        && TryFixedArrayBounds(reference!, out int existingR1, out int existingC1, out int existingR2, out int existingC2)
                        && RangesOverlapInclusive((r1, c1, r2, c2), (existingR1, existingC1, existingR2, existingC2))) {
                        if (replaceAnchor && !replace && existingR1 == r1 && existingC1 == c1 && cell.CellMetadataIndex != null
                            && string.Equals(cell.Reference, ExcelA1.CellReference(r1, c1), StringComparison.OrdinalIgnoreCase)) {
                            EnsureDynamicArrayWriteIndex();
                            if (SpillOwnership.WriteRanges.Contains((r1, c1, existingR2, existingC2))) {
                                replace = true;
                                continue;
                            }
                        }
                        throw new InvalidOperationException($"Array formula range '{a1Range}' overlaps existing array formula range '{reference}'.");
                    }
                }

                if (replace) {
                    // A loaded anchor can claim a range containing independently edited cells.
                    // Never erase a child unless its value belongs to the previous spill.
                    FixedArraySheetIndex index = BuildFixedArraySheetIndex();
                    TryCaptureOriginalDynamicSpillCaches(index);
                    var owner = index.DynamicOwners.FirstOrDefault(item => item.Top == r1 && item.Left == c1);
                    if (owner == null || index.Cells.Values.Any(child =>
                        TryParseCellReference(child.Reference ?? "", out int row, out int column)
                        && row >= r1 && row <= owner.Bottom && column >= c1 && column <= owner.Right
                        && (row != r1 || column != c1)
                        && !IsOwnedDynamicSpillCachedCell(child, DynamicCellKey(row, column))))
                        throw new InvalidOperationException("Clear the existing array formula before replacing an unverified spill.");
                    ClearArrayFormula(a1Range);
                }
                var topLeft = GetCell(r1, c1);
                bool retainsCachedValue = topLeft.ValueText != null;
                ClearCellValueMetadata(topLeft);
                ExcelWorksheetScan.ClearInlineText(topLeft);
                topLeft.CellMetadataIndex = dynamic ? EnsureDynamicArrayMetadata() : null;
                topLeft.CellFormula = new ExcelGridFormula(safeFormula) {
                    FormulaType = ExcelFormulaKind.Array,
                    Reference = a1Range
                };
                if (retainsCachedValue) {
                    ExcelWorksheetScan.FindFormula(topLeft)!.CalculateCell = true;
                }
                _excelDocument.MarkFormulaAuthored(
                    ExcelPartRef.WorksheetForMetadata(this).Uri,
                    ExcelA1.CellReference(r1, c1),
                    retainedCachedValue: retainsCachedValue);
                for (int row = r1; row <= r2; row++) {
                    for (int column = c1; column <= c2; column++) {
                        if (row == r1 && column == c1) continue;
                        var cell = GetCell(row, column);
                        ClearCellValueMetadata(cell);
                        cell.CellFormula = null;
                        cell.ValueText = null;
                        ExcelWorksheetScan.ClearInlineText(cell);
                    }
                }

                InvalidateDynamicArrayWriteIndex();
            });
        }

        internal void SetLegacyArrayFormula(string a1Range, string formula, System.Threading.CancellationToken cancellationToken = default,
            bool dynamic = false) {
            if (string.IsNullOrWhiteSpace(formula)) throw new ArgumentNullException(nameof(formula));
            string safeFormula = Utilities.ExcelSanitizer.SanitizeFormula(formula, document: _excelDocument);
            int r2;
            int c2;
            if (!ExcelA1.TryParseRange(a1Range, out int r1, out int c1, out r2, out c2)) {
                (r1, c1) = ExcelA1.ParseCellRef(a1Range);
                if (r1 <= 0 || c1 <= 0) {
                    throw new ArgumentException($"Invalid A1 range '{a1Range}'.", nameof(a1Range));
                }
                r2 = r1;
                c2 = c1;
            }

            WriteLock(() => {
                for (int row = r1; row <= r2; row++) {
                    for (int column = c1; column <= c2; column++) {
                        cancellationToken.ThrowIfCancellationRequested();
                        var member = GetCell(row, column);
                        ClearCellValueMetadata(member);
                        if (row != r1 || column != c1) member.CellFormula = null;
                    }
                }
                var topLeft = GetCell(r1, c1);
                bool retainsCachedValue = topLeft.ValueText != null;
                if (dynamic) {
                    topLeft.CellMetadataIndex = EnsureDynamicArrayMetadata();
                    InvalidateDynamicArrayWriteIndex();
                }
                topLeft.CellFormula = new ExcelGridFormula(safeFormula) {
                    FormulaType = ExcelFormulaKind.Array,
                    Reference = a1Range
                };
                if (retainsCachedValue) {
                    ExcelWorksheetScan.FindFormula(topLeft)!.CalculateCell = true;
                }
                _excelDocument.MarkFormulaAuthored(
                    ExcelPartRef.WorksheetForMetadata(this).Uri,
                    ExcelA1.CellReference(r1, c1),
                    retainedCachedValue: retainsCachedValue);
            });
        }

        /// <summary>Marks the first cell of an imported data table as its owner. Every cell keeps the result it was saved with.</summary>
        internal void SetImportedDataTable(LegacyXls.Model.LegacyXlsDataTable dataTable) {
            WriteLock(() => {
                GetCell(dataTable.FirstRow, dataTable.FirstColumn).CellFormula = new ExcelGridFormula {
                    FormulaType = ExcelFormulaKind.DataTable,
                    Reference = dataTable.Range,
                    CalculateCell = dataTable.AlwaysCalculate ? true : null,
                    DataTable2D = dataTable.TwoInputs,
                    DataTableRow = dataTable.TwoInputs || dataTable.RowInput,
                    R1 = dataTable.Input1,
                    Input1Deleted = dataTable.Input1 == null ? true : null,
                    R2 = dataTable.Input2,
                    Input2Deleted = dataTable.TwoInputs && dataTable.Input2 == null ? true : null
                };
            });
        }

        /// <summary>
        /// Clears an array formula whose reference overlaps the supplied range or cell.
        /// </summary>
        public void ClearArrayFormula(string a1RangeOrCell) {
            var bounds = a1RangeOrCell.IndexOf(':') >= 0
                ? ExcelA1.ParseRange(a1RangeOrCell)
                : CellAsRange(a1RangeOrCell);

            WriteLock(() => {
                var arrayCells = ExcelWorksheetScan.FormulaCells(GetOrCreateSheetData())
                    .Where(c => ExcelWorksheetScan.FindFormula(c)?.FormulaType == ExcelFormulaKind.Array).ToList();
                foreach (ExcelGridCell array in arrayCells) {
                    if (TryFixedArrayBounds(ExcelWorksheetScan.FindFormula(array)?.Reference ?? string.Empty,
                        out int top, out int left, out int bottom, out int right)
                        && RangesOverlapInclusive(bounds, (top, left, bottom, right)))
                        EnsureTableHeaderValuesNotCleared(top, left, bottom, right);
                }
                foreach (var cell in arrayCells) {
                    string? reference = ExcelWorksheetScan.FindFormula(cell)?.Reference;
                    if (!string.IsNullOrWhiteSpace(reference)
                        && TryFixedArrayBounds(reference!, out int existingR1, out int existingC1, out int existingR2, out int existingC2)
                        && RangesOverlapInclusive(bounds, (existingR1, existingC1, existingR2, existingC2))) {
                        foreach (ExcelGridCell spillCell in ExcelWorksheetScan.Cells(GetOrCreateSheetData()).ToList()) {
                            if (!TryParseCellReference(spillCell.Reference ?? "", out int row, out int column)
                                || row < existingR1 || row > existingR2 || column < existingC1 || column > existingC2)
                                continue;
                            spillCell.CellFormula = null;
                            spillCell.ValueText = null;
                            ExcelWorksheetScan.RemoveInlineString(spillCell);
                            ClearCellValueMetadataAttribute(spillCell);
                            spillCell.ValueType = null;
                            if (ReferenceEquals(spillCell, cell)) spillCell.CellMetadataIndex = null;
                            DynamicSpillCacheSnapshots.Remove(DynamicCellKey(row, column));
                        }
                        SpillOwnership.WrittenOwners.Remove(DynamicCellKey(existingR1, existingC1));
                    }
                }

                InvalidateDynamicArrayWriteIndex();
            });
        }
    }
}
