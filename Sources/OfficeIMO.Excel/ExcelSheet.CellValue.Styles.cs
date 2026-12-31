using OfficeIMO.OpenXml.Internal;
using System.Globalization;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {

        /// <summary>
        /// Applies bold font to a single cell.
        /// </summary>
        /// <param name="row">The 1-based row index of the cell to modify.</param>
        /// <param name="column">The 1-based column index of the cell to modify.</param>
        /// <param name="bold">Whether the font should be bold (true) or regular (false).</param>
        internal void CellBold(int row, int column, bool bold = true) {
            ExcelStyleOperation operation = ExcelStyleOperation.Flagged(ExcelStyleOperationKind.Bold, bold);
            if (!TryDeferCellStyle(row, column, operation)) WriteCellStyle(row, column, operation);
        }

        /// <summary>
        /// Applies italic font styling to a single cell.
        /// </summary>
        /// <param name="row">The 1-based row index of the cell to modify.</param>
        /// <param name="column">The 1-based column index of the cell to modify.</param>
        /// <param name="italic">Whether the font should be italic (true) or regular (false).</param>
        internal void CellItalic(int row, int column, bool italic = true) {
            ExcelStyleOperation operation = ExcelStyleOperation.Flagged(ExcelStyleOperationKind.Italic, italic);
            if (!TryDeferCellStyle(row, column, operation)) WriteCellStyle(row, column, operation);
        }

        /// <summary>
        /// Applies underline font styling to a single cell.
        /// </summary>
        /// <param name="row">The 1-based row index of the cell to modify.</param>
        /// <param name="column">The 1-based column index of the cell to modify.</param>
        /// <param name="underline">Whether the font should be underlined (true) or not (false).</param>
        internal void CellUnderline(int row, int column, bool underline = true) {
            ExcelStyleOperation operation = ExcelStyleOperation.Underline(underline);
            if (!TryDeferCellStyle(row, column, operation)) WriteCellStyle(row, column, operation);
        }

        /// <summary>Applies a native Excel underline style to a single cell.</summary>
        internal void CellUnderline(int row, int column, OfficeTextDecorationStyle underlineStyle) {
            ExcelStyleOperation operation = ExcelStyleOperation.Underline(underlineStyle);
            if (!TryDeferCellStyle(row, column, operation)) WriteCellStyle(row, column, operation);
        }

        /// <summary>
        /// Applies strikethrough font styling to a single cell.
        /// </summary>
        internal void CellStrikethrough(int row, int column, bool strikethrough = true) {
            ExcelStyleOperation operation = ExcelStyleOperation.Flagged(ExcelStyleOperationKind.Strike, strikethrough);
            if (!TryDeferCellStyle(row, column, operation)) WriteCellStyle(row, column, operation);
        }

        /// <summary>Applies baseline, superscript, or subscript alignment to a single cell.</summary>
        internal void CellVerticalTextAlignment(int row, int column, OfficeTextBaseline alignment) {
            ExcelStyleOperation operation = ExcelStyleOperation.VerticalTextAlignment(alignment);
            if (!TryDeferCellStyle(row, column, operation)) WriteCellStyle(row, column, operation);
        }

        /// <summary>
        /// Applies or clears wrap text on a single cell.
        /// </summary>
        /// <param name="row">The 1-based row index of the cell to modify.</param>
        /// <param name="column">The 1-based column index of the cell to modify.</param>
        /// <param name="wrapText">Whether text should wrap within the cell.</param>
        internal void CellWrapText(int row, int column, bool wrapText = true) {
            if (TryDeferCellStyle(row, column, ExcelStyleOperation.Flagged(ExcelStyleOperationKind.WrapText, wrapText))) return;
            WriteCellStyle(row, column, cell => {
                ApplyWrapText(cell, wrapText);
            });
        }

        internal void ClearFontProperty(int row, int column, string name) {
            ExcelStyleOperation operation = ExcelStyleOperation.ClearFontProperty(name);
            if (!TryDeferCellStyle(row, column, operation)) WriteCellStyle(row, column, operation);
        }

        /// <summary>
        /// Applies a font family name to a single cell.
        /// </summary>
        /// <param name="row">The 1-based row index of the cell to modify.</param>
        /// <param name="column">The 1-based column index of the cell to modify.</param>
        /// <param name="fontName">The font family name to assign.</param>
        internal void CellFontName(int row, int column, string fontName) {
            if (string.IsNullOrWhiteSpace(fontName)) return;
            if (TryDeferFontName(row, column, fontName)) return;
            WriteCellStyle(row, column, cell => {
                ApplyFontName(cell, fontName);
            });
        }

        /// <summary>
        /// Applies a font size to a single cell.
        /// </summary>
        /// <param name="row">The 1-based row index of the cell to modify.</param>
        /// <param name="column">The 1-based column index of the cell to modify.</param>
        /// <param name="fontSize">The positive physical font size.</param>
        internal void CellFontSize(int row, int column, OfficeLength fontSize) {
            if (fontSize <= OfficeLength.Zero) {
                throw new ArgumentOutOfRangeException(nameof(fontSize), "Font size must be positive.");
            }

            ExcelStyleOperation operation = ExcelStyleOperation.FontSize(fontSize);
            if (!TryDeferCellStyle(row, column, operation)) WriteCellStyle(row, column, operation);
        }

        /// <summary>
        /// Applies solid background to a single cell. Accepts #RRGGBB or #AARRGGBB.
        /// </summary>
        /// <param name="row">The 1-based row index of the cell to fill.</param>
        /// <param name="column">The 1-based column index of the cell to fill.</param>
        /// <param name="hexColor">The background color expressed as an ARGB or RGB hex string.</param>
        internal void CellBackground(int row, int column, string hexColor) {
            if (string.IsNullOrWhiteSpace(hexColor)) return;
            if (TryDeferCellStyle(row, column, ExcelStyleOperation.Fill(new ExcelStyleColor("rgb", NormalizeHexColor(hexColor)), hexColor))) return;
            WriteCellStyle(row, column, cell => {
                ApplyBackground(cell, hexColor);
            });
        }

        /// <summary>
        /// Applies solid background to a single cell using an OfficeIMO color.
        /// </summary>
        /// <param name="row">The 1-based row index of the cell to fill.</param>
        /// <param name="column">The 1-based column index of the cell to fill.</param>
        /// <param name="color">Background color. Native theme roles remain linked to the workbook theme.</param>
        internal void CellBackground(int row, int column, OfficeIMO.OfficeColor color) {
            ExcelStyleOperation operation = FillStyle(color);
            if (!TryDeferCellStyle(row, column, operation)) WriteCellStyle(row, column, operation);
        }

        /// <summary>The solid fill change for a color, resolved against the workbook theme.</summary>
        internal ExcelStyleOperation FillStyle(OfficeIMO.OfficeColor color) {
            OfficeTheme theme = _excelDocument.EffectiveCreationTheme;
            _fillStyles ??= new ExcelRecentStyleOperations<OfficeColor>();
            if (_fillStyles.TryGet(color, theme, out ExcelStyleOperation? known)) return known!;
            return _fillStyles.Keep(color, theme, ExcelStyleOperation.Fill(ExcelStyleColor.From(color, theme), color));
        }

        /// <summary>
        /// Applies a number format to the specified cell.
        /// </summary>
        /// <param name="row">The 1-based row index.</param>
        /// <param name="column">The 1-based column index.</param>
        /// <param name="numberFormat">The number format code to apply.</param>
        internal void FormatCell(int row, int column, string numberFormat) {
            if (TryDeferNumberFormat(row, column, numberFormat)) return;
            WriteCellStyle(row, column, ApplyCellNumberFormat, new CellNumberFormat(row, column, ExcelStyleOperation.NumberFormat(numberFormat)));
        }

        /// <summary>
        /// Tries to read the display text of a cell at the given position.
        /// Returns false if the cell is blank or out of bounds.
        /// </summary>
        /// <param name="row">The 1-based row index of the cell to inspect.</param>
        /// <param name="column">The 1-based column index of the cell to inspect.</param>
        /// <param name="text">When this method returns, contains the extracted cell text if successful; otherwise, an empty string.</param>
        /// <returns><see langword="true"/> if text was read successfully; otherwise, <see langword="false"/>.</returns>
        public bool TryGetCellText(int row, int column, out string text) =>
            TryGetCellText(row, column, null, out text);

        // Conversion operations may reuse one immutable shared-string snapshot while
        // independent public calls still observe edits to the workbook's native roots.
        internal bool TryGetCellText(int row, int column, SharedStringCache? sharedStrings, out string text) {
            text = string.Empty;
            try {
                if (sharedStrings == null && DeferredEntry is { } entry && _excelDocument.HasOwnedLegacyXlsProjection) {
                    if (row < 1 || row > ExcelA1.MaxRows || column < 1 || column > ExcelA1.MaxColumns) return false;
                    if (_excelDocument.TryReadUneditedLegacyXlsCell(entry, row, column, out string? original)) {
                        text = original ?? string.Empty;
                        return original != null;
                    }
                    ExcelCellData value = FormulaModel.ReadValue(row, column);
                    text = value.CachedText ?? value.Formula ?? string.Empty;
                    return !value.IsBlank;
                }

                if (!_excelDocument.IsMaterializingDeferredDataSetImport) {
                    if (_excelDocument.HasDeferredDirectDataSetImport) {
                        _excelDocument.MaterializeDeferredDataSetImportPreservingFastSaveModel();
                    } else {
                        MaterializeDeferredDataSetImportIfNeeded();
                    }
                }

                using Locking.ReadScope read = EnterCellReadLock();
                ExcelGridCell? cell = FindSnapshotCell(row, column, out ExcelStoredCell? compact);
                if (compact is { } stored) return TryReadStoredCellText(stored, sharedStrings, out text);
                if (cell == null) return false;
                // Resolve shared string if needed
                if (cell.ValueType != null && cell.ValueType.Value == ExcelCellValueType.SharedString) {
                    if (TryParseCellTextSharedStringIndex(cell.Markup.InnerText, out int ssid)) {
                        string? sharedText = (sharedStrings ?? BuildCellTextSharedStringSnapshot()).Get(ssid);
                        if (sharedText != null) {
                            text = sharedText;
                            return true;
                        }

                        return false;
                    }
                }
                text = GetCellText(cell);
                if (string.IsNullOrEmpty(text) && cell.CellFormula != null && cell.ValueText == null && cell.InlineString.IsNone) {
                    text = cell.CellFormula.Text ?? string.Empty;
                }

                return cell.ValueText != null || cell.InlineString.Exists || !string.IsNullOrEmpty(text);
            } catch { return false; }
        }

        /// <summary>
        /// Tries to read the native value metadata of a cell at the given position.
        /// </summary>
        /// <param name="row">The 1-based row index of the cell to inspect.</param>
        /// <param name="column">The 1-based column index of the cell to inspect.</param>
        /// <param name="snapshot">When this method returns, contains the cell value metadata if successful; otherwise, <see langword="null"/>.</param>
        /// <returns><see langword="true"/> when the cell exists and carries a value, inline string, or formula.</returns>
        public bool TryGetCellValueSnapshot(int row, int column, out ExcelNativeCellValueInfo? snapshot) {
            snapshot = null;
            try {
                MaterializeDeferredDataSetImportForReading();
                using Locking.ReadScope read = EnterCellReadLock();
                ExcelGridCell? cell = FindSnapshotCell(row, column, out ExcelStoredCell? compact);
                snapshot = CreateCellValueSnapshot(cell, compact, null, null);
                return snapshot != null;
            } catch {
                return false;
            }
        }

        /// <summary>
        /// Reads the native value metadata of one column for a range of rows in a single pass.
        /// </summary>
        /// <remarks>
        /// Each element is what <see cref="TryGetCellValueSnapshot"/> returns for that row, or <see langword="null"/>
        /// where it returns <see langword="false"/>. Reading a whole column this way resolves shared strings and date
        /// formats once instead of once per cell.
        /// </remarks>
        /// <param name="column">The 1-based column index to read.</param>
        /// <param name="firstRow">The 1-based first row to read.</param>
        /// <param name="lastRow">The 1-based last row to read.</param>
        /// <returns>One snapshot or <see langword="null"/> per row from <paramref name="firstRow"/> to <paramref name="lastRow"/>.</returns>
        public IReadOnlyList<ExcelNativeCellValueInfo?> GetCellValueSnapshots(int column, int firstRow, int lastRow) {
            if (column < 1 || column > ExcelA1.MaxColumns) throw new ArgumentOutOfRangeException(nameof(column));
            if (firstRow < 1 || firstRow > ExcelA1.MaxRows) throw new ArgumentOutOfRangeException(nameof(firstRow));
            if (lastRow < firstRow || lastRow > ExcelA1.MaxRows) throw new ArgumentOutOfRangeException(nameof(lastRow));

            var snapshots = new ExcelNativeCellValueInfo?[lastRow - firstRow + 1];
            SharedStringCache sharedStrings;
            var dateStyles = new Dictionary<uint, bool>();
            try {
                MaterializeDeferredDataSetImportForReading();
            } catch {
                return snapshots;
            }

            using Locking.ReadScope read = EnterCellReadLock();
            try {
                sharedStrings = BuildCellTextSharedStringSnapshot();
            } catch {
                return snapshots;
            }

            // One walk over the rows finds each requested row, so gaps cost nothing; the first row with an index wins,
            // as a single-cell lookup finds it.
            var rows = new ExcelGridRow?[snapshots.Length];
            ExcelWorksheetGrid sheetData = GetOrCreateSheetData();
            int previousRowIndex = 0;
            foreach (ExcelGridRow row in sheetData.Rows) {
                int rowIndex = row.ResolveRowIndex(ref previousRowIndex);
                if (rowIndex >= firstRow && rowIndex <= lastRow && rows[rowIndex - firstRow] == null) rows[rowIndex - firstRow] = row;
            }

            for (int i = 0; i < snapshots.Length; i++) {
                if (rows[i] == null) continue;
                try {
                    ExcelGridCell? cell = FindSnapshotCell(rows[i], firstRow + i, column, out ExcelStoredCell? compact);
                    snapshots[i] = CreateCellValueSnapshot(cell, compact, sharedStrings, dateStyles);
                } catch {
                    snapshots[i] = null;
                }
            }

            return snapshots;
        }

        /// <summary>
        /// Reads one column's cell texts from a table whose rows still wait for the direct writer, so they stay on it: each
        /// as <see cref="TryGetCellText(int, int, out string)"/> reads it once written, or null for an empty cell. Returns
        /// false when the rows cannot answer, and the caller reads the cells. With <paramref name="numbersReadAsNumbers"/>,
        /// a number that <see cref="GetCellValueSnapshots"/> would read as a date also returns false.
        /// </summary>
        internal bool TryReadDeferredColumnTexts(int column, int firstRow, int lastRow, bool numbersReadAsNumbers, out string?[] texts) =>
            _excelDocument.TryReadDeferredTabularCellTexts(this, lastRow - firstRow + 1, index => (firstRow + index, column), out texts,
                numbersReadAsNumbers);

        private void MaterializeDeferredDataSetImportForReading() {
            if (_excelDocument.IsMaterializingDeferredDataSetImport) return;
            if (_excelDocument.HasDeferredDirectDataSetImport) {
                _excelDocument.MaterializeDeferredDataSetImportPreservingFastSaveModel();
            } else {
                MaterializeDeferredDataSetImportIfNeeded();
            }
        }

        /// <summary>Reads stored text without turning the value into a worksheet element.</summary>
        private bool TryReadStoredCellText(in ExcelStoredCell cell, SharedStringCache? sharedStrings, out string text) {
            text = string.Empty;
            if (cell.Value is not string value) return false;

            if (cell.Type == ExcelStoredCellType.SharedString) {
                if (!TryParseCellTextSharedStringIndex(value, out int index)) return true;
                string? sharedText = (sharedStrings ?? BuildCellTextSharedStringSnapshot()).Get(index);
                if (sharedText == null) return false;
                text = sharedText;
            } else {
                text = cell.IsEscapedText ? Utilities.ExcelSanitizer.DecodeXString(value) : value;
            }

            return true;
        }

        /// <summary>
        /// Builds the value metadata of an existing cell, or null when it carries no value, inline string or formula.
        /// Bulk reads pass their shared-string snapshot and a cache of which styles format dates.
        /// </summary>
        private ExcelNativeCellValueInfo? CreateCellValueSnapshot(
            ExcelGridCell? cell, ExcelStoredCell? compact, SharedStringCache? sharedStrings, Dictionary<uint, bool>? dateStyles) {
            if (compact is { } stored) {
                if (stored.Value == null) return null;
                TryReadStoredCellText(stored, sharedStrings, out string text);
                // Inline text is no value of its own in markup either, so the snapshot shows the text it reads as.
                return CreateCellValueSnapshot(text, stored.Type == ExcelStoredCellType.InlineString ? null : stored.Value, null, stored.ValueType,
                    stored.HasStyle ? stored.Style : 0U, dateStyles);
            }

            if (cell == null) return null;
            string resolved = GetCellText(cell, sharedStrings);
            string? value = cell.ValueText;
            string? formula = cell.CellFormula is { } expression ? expression.Text ?? string.Empty : null;
            bool hasInline = cell.InlineString.Exists;
            if (value == null && !hasInline && string.IsNullOrEmpty(resolved)) {
                resolved = formula ?? string.Empty;
                if (resolved.Length == 0) return null;
            }
            return CreateCellValueSnapshot(resolved, value, formula, cell.ValueType,
                cell.StyleIndex ?? 0U, dateStyles);
        }

        private ExcelNativeCellValueInfo CreateCellValueSnapshot(string text, string? value, string? formula,
            ExcelCellValueType? type, uint styleIndex, Dictionary<uint, bool>? dateStyles) {
            ExcelCellValueKind kind = formula != null ? ExcelCellValueKind.Formula : type switch {
                ExcelCellValueType.SharedString or ExcelCellValueType.String or ExcelCellValueType.InlineString => ExcelCellValueKind.Text,
                ExcelCellValueType.Boolean => ExcelCellValueKind.Boolean,
                ExcelCellValueType.Error => ExcelCellValueKind.Error,
                null or ExcelCellValueType.Number => ExcelCellValueKind.Number,
                _ => ExcelCellValueKind.Other
            };

            string storedValue = value ?? text;
            DateTime? dateTimeValue = null;
            bool formulaHasNumericCache = kind == ExcelCellValueKind.Formula && type is null or ExcelCellValueType.Number;
            if ((kind == ExcelCellValueKind.Number || formulaHasNumericCache)
                && OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(storedValue, NumberStyles.Float, CultureInfo.InvariantCulture, out double serial)
                && IsDateStyle(styleIndex, dateStyles)) {
                try {
                    dateTimeValue = ExcelDateSystemConverter.FromSerial(serial, _excelDocument.DateSystem);
                    if (kind == ExcelCellValueKind.Number) kind = ExcelCellValueKind.DateTime;
                } catch (ArgumentException) {
                    // Retain the numeric kind when the serial cannot be represented by DateTime.
                }
            }

            return new ExcelNativeCellValueInfo(kind, text, formula ?? storedValue, type, dateTimeValue);
        }

        private bool IsDateStyle(uint styleIndex, Dictionary<uint, bool>? cache) {
            if (cache == null) return GetCellStyleByIndex(styleIndex).IsDateLike;
            if (!cache.TryGetValue(styleIndex, out bool isDate)) {
                isDate = GetCellStyleByIndex(styleIndex).IsDateLike;
                cache.Add(styleIndex, isDate);
            }

            return isDate;
        }

        private void ApplyWrapText(int row, int column) {
            var cell = GetCell(row, column);
            ApplyWrapText(cell);
        }

        private void ApplyAutomaticCellFormatting(ExcelGridCell cell, object? value, bool wroteNumber) {
            if (!RequiresAutomaticCellFormatting(value, wroteNumber)) {
                return;
            }

            // Using Excel's built-in date format code 14 (invariant short date)
            if (IsAutomaticDate(value, wroteNumber)) {
                ApplyBuiltInNumberFormat(cell, 14);
            }

            if (IsAutomaticDuration(value)) {
                // Built-in format 46 renders durations using the invariant [h]:mm:ss pattern
                ApplyBuiltInNumberFormat(cell, 46);
            }

            // Enable wrap text when value contains new lines so Excel renders multiple lines correctly
            if (value is string s && (s.Contains("\n") || s.Contains("\r"))) {
                ApplyWrapText(cell);
            }
        }

        private static bool RequiresAutomaticCellFormatting(object? value, bool wroteNumber) {
            return IsAutomaticDate(value, wroteNumber)
                || IsAutomaticDuration(value)
                || value is string s && (s.Contains("\n") || s.Contains("\r"));
        }

        private static bool IsAutomaticDate(object? value, bool wroteNumber) =>
#if NET6_0_OR_GREATER
            wroteNumber && value is DateTime or DateTimeOffset or DateOnly;
#else
            wroteNumber && value is DateTime or DateTimeOffset;
#endif

        private static bool IsAutomaticDuration(object? value) =>
#if NET6_0_OR_GREATER
            value is TimeSpan or TimeOnly;
#else
            value is TimeSpan;
#endif

        /// <summary>The style an appended cell takes for its value, or null when the value needs none.</summary>
        private uint? GetAppendedCellStyleIndex(
            object? value,
            bool wroteNumber,
            uint baseStyleIndex,
            ref Dictionary<uint, uint>? dateStyleIndexes,
            ref Dictionary<uint, uint>? durationStyleIndexes,
            ref Dictionary<uint, uint>? wrapStyleIndexes) {
            if (IsAutomaticDate(value, wroteNumber)) {
                return GetOrAddBuiltInNumberFormatStyleIndex(ref dateStyleIndexes, baseStyleIndex, 14);
            }

            if (IsAutomaticDuration(value)) {
                return GetOrAddBuiltInNumberFormatStyleIndex(ref durationStyleIndexes, baseStyleIndex, 46);
            }

            return value is string s && (s.Contains("\n") || s.Contains("\r"))
                ? GetOrAddWrapTextStyleIndex(ref wrapStyleIndexes, baseStyleIndex)
                : null;
        }

        private uint GetOrAddBuiltInNumberFormatStyleIndex(ref Dictionary<uint, uint>? styleIndexes, uint baseStyleIndex, uint builtInFormatId) {
            styleIndexes ??= new Dictionary<uint, uint>();
            if (!styleIndexes.TryGetValue(baseStyleIndex, out uint styleIndex)) {
                styleIndex = GetOrCreateBuiltInNumberFormatStyleIndex(baseStyleIndex, builtInFormatId);
                styleIndexes[baseStyleIndex] = styleIndex;
            }

            return styleIndex;
        }

        private uint GetOrAddWrapTextStyleIndex(ref Dictionary<uint, uint>? styleIndexes, uint baseStyleIndex) {
            styleIndexes ??= new Dictionary<uint, uint>();
            if (!styleIndexes.TryGetValue(baseStyleIndex, out uint styleIndex)) {
                styleIndex = GetOrCreateWrapTextStyleIndex(baseStyleIndex);
                styleIndexes[baseStyleIndex] = styleIndex;
            }

            return styleIndex;
        }

        private uint GetOrCreateBuiltInNumberFormatStyleIndex(uint baseStyleIndex, uint builtInFormatId) =>
            _excelDocument.EditCellStyles(styles => styles.DeriveNumberFormat(baseStyleIndex, builtInFormatId));

        private uint GetOrCreateWrapTextStyleIndex(uint baseStyleIndex) =>
            _excelDocument.ApplyCellStyle(baseStyleIndex, ExcelStyleOperation.Flagged(ExcelStyleOperationKind.WrapText, true));

        private void ApplyWrapText(ExcelGridCell cell, bool wrapText = true) {
            ApplyOwnedStyle(cell, ExcelStyleOperation.Flagged(ExcelStyleOperationKind.WrapText, wrapText));
        }

        /// <summary>
        /// Enables WrapText for every cell in a column within a given row range, under one write lock.
        /// </summary>
        /// <param name="fromRow">The first 1-based row index in the range.</param>
        /// <param name="toRow">The last 1-based row index in the range.</param>
        /// <param name="column">The 1-based column index whose cells should wrap.</param>
        internal void WrapCells(int fromRow, int toRow, int column) {
            if (fromRow < 1 || toRow < fromRow || column < 1) return;
            WriteLockConditional(() => {
                PrepareCellStyleTables();
                for (int r = fromRow; r <= toRow; r++) {
                    ApplyWrapText(r, column);
                }
            });
        }

        /// <summary>
        /// Enables WrapText for the specified column and pins the target column width.
        /// Useful when mixed with auto-fit operations so wrapped columns keep a predictable width.
        /// </summary>
        /// <param name="fromRow">The first 1-based row index in the range.</param>
        /// <param name="toRow">The last 1-based row index in the range.</param>
        /// <param name="column">The 1-based column index whose cells should wrap.</param>
        /// <param name="targetColumnWidth">The character or physical width to enforce when wrapping.</param>
        internal void WrapCells(int fromRow, int toRow, int column, ExcelColumnWidth targetColumnWidth) {
            WrapCells(fromRow, toRow, column);
            if (targetColumnWidth.ToCharacters(this) > 0) {
                try { SetColumnWidth(column, targetColumnWidth); } catch { }
            }
        }

        /// <summary>
        /// Applies a horizontal alignment to a single cell.
        /// </summary>
        /// <param name="row">The 1-based row index of the cell to align.</param>
        /// <param name="column">The 1-based column index of the cell to align.</param>
        /// <param name="alignment">The horizontal alignment value to apply.</param>
        internal void CellAlign(int row, int column, ExcelHorizontalAlignment alignment) {
            ExcelStyleOperation operation = ExcelStyleOperation.HorizontalAlignment(alignment);
            if (!TryDeferCellStyle(row, column, operation)) WriteCellStyle(row, column, operation);
        }

        internal void CellLayout(int row, int column, ExcelHorizontalAlignment? horizontal,
            ExcelVerticalAlignment? vertical, bool? wrap,
            Dictionary<(uint BaseStyle, ExcelHorizontalAlignment? Horizontal,
                ExcelVerticalAlignment? Vertical, bool? Wrap), uint> styleIndexes) {
            if (!horizontal.HasValue && !vertical.HasValue && !wrap.HasValue) return;
            WriteCellStyle(row, column, cell => {
                uint baseStyle = cell.StyleIndex ?? 0U;
                var key = (baseStyle, horizontal, vertical, wrap);
                if (!styleIndexes.TryGetValue(key, out uint styleIndex)) {
                    styleIndex = _excelDocument.EditCellStyles(styles => styles.DeriveAlignment(baseStyle, alignment => {
                        if (horizontal.HasValue) alignment.SetAttribute("horizontal", horizontal.Value.ToOpenXmlToken());
                        if (vertical.HasValue) alignment.SetAttribute("vertical", vertical.Value.ToOpenXmlToken());
                        if (wrap.HasValue) alignment.SetBooleanAttribute("wrapText", wrap.Value ? true : null);
                    }));
                    styleIndexes.Add(key, styleIndex);
                }
                cell.StyleIndex = styleIndex;
            });
        }

        /// <summary>Changes the format of a cell by a rule that a key identifies, so cells with the same format and key share the result.</summary>
        internal void CellDerivedStyle(int row, int column, string key, Dictionary<(uint BaseStyle, string Key), uint> cache,
            Func<ExcelStylesheet, uint, OfficeTheme, uint> derive) =>
            WriteCellStyle(row, column, cell => {
                uint baseStyle = cell.StyleIndex ?? 0U;
                if (!cache.TryGetValue((baseStyle, key), out uint styleIndex)) {
                    OfficeTheme theme = _excelDocument.EffectiveCreationTheme;
                    styleIndex = _excelDocument.EditCellStyles(styles => derive(styles, baseStyle, theme));
                    cache.Add((baseStyle, key), styleIndex);
                }
                cell.StyleIndex = styleIndex;
            });

        /// <summary>
        /// Sets or clears shrink-to-fit text alignment on a single cell.
        /// </summary>
        /// <param name="row">The 1-based row index of the cell to align.</param>
        /// <param name="column">The 1-based column index of the cell to align.</param>
        /// <param name="shrinkToFit">Whether cell text should shrink horizontally to fit.</param>
        internal void CellShrinkToFit(int row, int column, bool shrinkToFit = true) {
            ExcelStyleOperation operation = ExcelStyleOperation.Flagged(ExcelStyleOperationKind.ShrinkToFit, shrinkToFit);
            if (!TryDeferCellStyle(row, column, operation)) WriteCellStyle(row, column, operation);
        }

        /// <summary>
        /// Applies Excel text rotation to a single cell.
        /// </summary>
        /// <param name="row">The 1-based row index of the cell to align.</param>
        /// <param name="column">The 1-based column index of the cell to align.</param>
        /// <param name="rotation">Open XML text rotation value. Use 0-90 for upward rotation, 91-180 for downward rotation, or 255 for stacked vertical text.</param>
        internal void CellTextRotation(int row, int column, int rotation) {
            ExcelStyleOperation operation = TextRotationStyle(rotation);
            if (!TryDeferCellStyle(row, column, operation)) WriteCellStyle(row, column, operation);
        }

        /// <summary>The text rotation change, validated as Excel accepts it.</summary>
        internal static ExcelStyleOperation TextRotationStyle(int rotation) {
            if ((rotation < 0 || rotation > 180) && rotation != 255) {
                throw new ArgumentOutOfRangeException(nameof(rotation), "Text rotation must be between 0 and 180, or 255 for stacked vertical text.");
            }

            return ExcelStyleOperation.TextRotation(rotation);
        }

        /// <summary>
        /// Applies a vertical alignment to a single cell.
        /// </summary>
        /// <param name="row">The 1-based row index of the cell to align.</param>
        /// <param name="column">The 1-based column index of the cell to align.</param>
        /// <param name="alignment">The vertical alignment value to apply.</param>
        internal void CellVerticalAlign(int row, int column, ExcelVerticalAlignment alignment) {
            ExcelStyleOperation operation = ExcelStyleOperation.VerticalAlignment(alignment);
            if (!TryDeferCellStyle(row, column, operation)) WriteCellStyle(row, column, operation);
        }

        /// <summary>
        /// Applies the same border style to all sides of a single cell.
        /// </summary>
        /// <param name="row">The 1-based row index of the cell to style.</param>
        /// <param name="column">The 1-based column index of the cell to style.</param>
        /// <param name="style">The border style to apply on all four sides.</param>
        /// <param name="color">Optional literal or theme-based border color.</param>
        internal void CellBorder(int row, int column, ExcelBorderStyle style, OfficeColor? color = null) =>
            CellBorder(row, column, ExcelCellBorders.All, style, color);

        /// <summary>
        /// Applies diagonal border lines to a single cell.
        /// </summary>
        /// <param name="row">The 1-based row index of the cell to style.</param>
        /// <param name="column">The 1-based column index of the cell to style.</param>
        /// <param name="style">The diagonal border style.</param>
        /// <param name="color">Optional literal or theme-based border color.</param>
        /// <param name="diagonalUp">Whether to draw the bottom-left to top-right diagonal.</param>
        /// <param name="diagonalDown">Whether to draw the top-left to bottom-right diagonal.</param>
        internal void CellDiagonalBorder(int row, int column, ExcelBorderStyle style, OfficeColor? color = null, bool diagonalUp = true, bool diagonalDown = true) {
            Func<ExcelStylesheet, uint, uint> derive = DiagonalBorderStyle(style, color, diagonalUp, diagonalDown);
            WriteCellStyle(row, column, cell => {
                uint baseStyle = cell.StyleIndex ?? 0U;
                cell.StyleIndex = _excelDocument.EditCellStyles(styles => derive(styles, baseStyle));
            });
        }

        /// <summary>Derives a style with diagonal border lines from the style a cell has.</summary>
        internal Func<ExcelStylesheet, uint, uint> DiagonalBorderStyle(ExcelBorderStyle style, OfficeColor? color, bool diagonalUp, bool diagonalDown) {
            ExcelStyleColor? nativeColor = color.HasValue ? ExcelStyleColor.From(color.Value, _excelDocument.EffectiveCreationTheme) : null;
            string token = style.ToOpenXmlToken();
            return (styles, baseStyle) => styles.DeriveBorder(baseStyle, border => {
                ExcelStylesheet.SetBorderSide(border, "diagonal", token, nativeColor);
                border.SetBooleanAttribute("diagonalUp", diagonalUp);
                border.SetBooleanAttribute("diagonalDown", diagonalDown);
            });
        }

        /// <summary>
        /// Applies a literal or theme-based font color to a single cell.
        /// </summary>
        /// <param name="row">The 1-based row index of the cell to recolor.</param>
        /// <param name="column">The 1-based column index of the cell to recolor.</param>
        /// <param name="color">The text color; native theme roles remain linked to the workbook theme.</param>
        internal void CellFontColor(int row, int column, OfficeColor color) {
            ExcelStyleOperation operation = FontColorStyle(color);
            if (!TryDeferCellStyle(row, column, operation)) WriteCellStyle(row, column, operation);
        }

        /// <summary>The font color change for a color, resolved against the workbook theme.</summary>
        internal ExcelStyleOperation FontColorStyle(OfficeColor color) {
            OfficeTheme theme = _excelDocument.EffectiveCreationTheme;
            _fontColorStyles ??= new ExcelRecentStyleOperations<OfficeColor>();
            if (_fontColorStyles.TryGet(color, theme, out ExcelStyleOperation? known)) return known!;
            return _fontColorStyles.Keep(color, theme, ExcelStyleOperation.FontColor(ExcelStyleColor.From(color, theme), color));
        }

        // Styling row after row usually repeats a few colors, so the changes made for recent colors are kept.
        private ExcelRecentStyleOperations<OfficeColor>? _fillStyles;
        private ExcelRecentStyleOperations<OfficeColor>? _fontColorStyles;

        private void ApplyFontName(ExcelGridCell cell, string fontName) =>
            ApplyOwnedStyle(cell, ExcelStyleOperation.FontName(fontName));

        private static string NormalizeHexColor(string hex) {
            hex = hex.Trim();
            if (hex.StartsWith("#")) hex = hex.Substring(1);
            if (hex.Length is not (6 or 8) || hex.Any(character => !((character >= '0' && character <= '9')
                || (character >= 'A' && character <= 'F') || (character >= 'a' && character <= 'f'))))
                throw new ArgumentException("A cell color must contain six RGB or eight ARGB hexadecimal digits.", nameof(hex));
            if (hex.Length == 6) return "FF" + hex.ToUpperInvariant();
            return hex.ToUpperInvariant();
        }

        private void ApplyBackground(ExcelGridCell cell, string hexColor) =>
            ApplyOwnedStyle(cell, ExcelStyleOperation.Fill(new ExcelStyleColor("rgb", NormalizeHexColor(hexColor)), hexColor));

        private void FillRangeCore(int firstRow, int firstColumn, int lastRow, int lastColumn, string hexColor) {
            ExcelStyleOperation operation = ExcelStyleOperation.Fill(new ExcelStyleColor("rgb", NormalizeHexColor(hexColor)), hexColor);
            ApplyStyleToRange(firstRow, firstColumn, lastRow, lastColumn, (styles, index) => styles.ApplyCellStyle(index, operation));
        }

        private void ApplyOwnedStyle(ExcelGridCell cell, ExcelStyleOperation operation) {
            uint baseStyle = cell.StyleIndex ?? 0U;
            cell.StyleIndex = _excelDocument.ApplyCellStyle(baseStyle, operation);
        }

        private void ApplyStyleToRange(int firstRow, int firstColumn, int lastRow, int lastColumn,
            Func<ExcelStylesheet, uint, uint> derive) {
            _excelDocument.EditCellStyles(styles => {
                var indexes = new Dictionary<uint, uint>();
                for (int row = firstRow; row <= lastRow; row++) {
                    for (int column = firstColumn; column <= lastColumn; column++) {
                        ExcelGridCell cell = GetCell(row, column);
                        uint baseStyle = cell.StyleIndex ?? 0U;
                        if (!indexes.TryGetValue(baseStyle, out uint index)) {
                            index = derive(styles, baseStyle);
                            indexes.Add(baseStyle, index);
                        }
                        cell.StyleIndex = index;
                    }
                }
                return true;
            });
        }

        private void ApplyBuiltInNumberFormat(int row, int column, uint builtInFormatId) {
            ExcelGridCell cell = GetCell(row, column);
            ApplyBuiltInNumberFormat(cell, builtInFormatId);
        }

        private void ApplyBuiltInNumberFormat(ExcelGridCell cell, uint builtInFormatId) {
            cell.StyleIndex = GetOrCreateBuiltInNumberFormatStyleIndex(cell.StyleIndex ?? 0U, builtInFormatId);
        }

        private void FormatCellCore(ExcelGridCell cell, int row, int column, string numberFormat) =>
            FormatCellCore(cell, row, column, ExcelStyleOperation.NumberFormat(numberFormat));

        private void FormatCellCore(ExcelGridCell cell, int row, int column, ExcelStyleOperation operation) {
            ApplyOwnedStyle(cell, operation);
            ClearHeaderCacheForCellMutation(row, column);
        }

        private readonly record struct CellNumberFormat(int Row, int Column, ExcelStyleOperation Operation);

        private static readonly Action<ExcelSheet, ExcelGridCell, CellNumberFormat> ApplyCellNumberFormat =
            static (sheet, cell, change) => sheet.FormatCellCore(cell, change.Row, change.Column, change.Operation);

        private void FormatRangeCore(int firstRow, int firstColumn, int lastRow, int lastColumn, string numberFormat) {
            ExcelStyleOperation operation = ExcelStyleOperation.NumberFormat(numberFormat);
            ApplyStyleToRange(firstRow, firstColumn, lastRow, lastColumn, (styles, index) => styles.ApplyCellStyle(index, operation));
            ClearHeaderCacheForCellMutation(firstRow, firstColumn);
            if (lastColumn != firstColumn) ClearHeaderCacheForCellMutation(firstRow, lastColumn);
        }

    }
}
