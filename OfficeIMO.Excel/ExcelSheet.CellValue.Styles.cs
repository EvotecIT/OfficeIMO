using OfficeIMO.OpenXml.Internal;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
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
            if (TryDeferCellStyle(row, column, ExcelStyleOperation.Flagged(ExcelStyleOperationKind.Bold, bold))) return;
            WriteCellStyle(row, column, cell => {
                ApplyFontBold(cell, bold);
            });
        }

        /// <summary>
        /// Applies italic font styling to a single cell.
        /// </summary>
        /// <param name="row">The 1-based row index of the cell to modify.</param>
        /// <param name="column">The 1-based column index of the cell to modify.</param>
        /// <param name="italic">Whether the font should be italic (true) or regular (false).</param>
        internal void CellItalic(int row, int column, bool italic = true) {
            if (TryDeferCellStyle(row, column, ExcelStyleOperation.Flagged(ExcelStyleOperationKind.Italic, italic))) return;
            WriteCellStyle(row, column, cell => {
                ApplyFontItalic(cell, italic);
            });
        }

        /// <summary>
        /// Applies underline font styling to a single cell.
        /// </summary>
        /// <param name="row">The 1-based row index of the cell to modify.</param>
        /// <param name="column">The 1-based column index of the cell to modify.</param>
        /// <param name="underline">Whether the font should be underlined (true) or not (false).</param>
        internal void CellUnderline(int row, int column, bool underline = true) {
            if (TryDeferCellStyle(row, column, ExcelStyleOperation.Underline(underline))) return;
            WriteCellStyle(row, column, cell => {
                ApplyFontUnderline(cell, underline);
            });
        }

        /// <summary>Applies a native Excel underline style to a single cell.</summary>
        internal void CellUnderline(int row, int column, ExcelUnderlineStyle underlineStyle) {
            if (TryDeferCellStyle(row, column, ExcelStyleOperation.Underline(underlineStyle))) return;
            WriteCellStyle(row, column, cell => {
                ApplyFontUnderline(cell, underlineStyle);
            });
        }

        /// <summary>
        /// Applies strikethrough font styling to a single cell.
        /// </summary>
        internal void CellStrikethrough(int row, int column, bool strikethrough = true) {
            if (TryDeferCellStyle(row, column, ExcelStyleOperation.Flagged(ExcelStyleOperationKind.Strike, strikethrough))) return;
            WriteCellStyle(row, column, cell => {
                ApplyFontStrikethrough(cell, strikethrough);
            });
        }

        /// <summary>Applies baseline, superscript, or subscript alignment to a single cell.</summary>
        internal void CellVerticalTextAlignment(int row, int column, ExcelVerticalTextAlignment alignment) {
            if (TryDeferCellStyle(row, column, ExcelStyleOperation.VerticalTextAlignment(alignment))) return;
            WriteCellStyle(row, column, cell => {
                ApplyFontVerticalTextAlignment(cell, alignment);
            });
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

            if (TryDeferCellStyle(row, column, ExcelStyleOperation.FontSize(fontSize))) return;
            WriteCellStyle(row, column, cell => {
                ApplyFontSize(cell, fontSize.ToPoints());
            });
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
            var spreadsheetColor = ExcelColor.ToSpreadsheetColor(color, _excelDocument.ColorTheme);
            if (TryDeferCellStyle(row, column, ExcelStyleOperation.Fill(ExcelStyleColor.From(color, _excelDocument.ColorTheme), color))) return;
            WriteCellStyle(row, column, cell => {
                ApplyBackground(cell, spreadsheetColor);
            });
        }

        /// <summary>
        /// Applies a number format to the specified cell.
        /// </summary>
        /// <param name="row">The 1-based row index.</param>
        /// <param name="column">The 1-based column index.</param>
        /// <param name="numberFormat">The number format code to apply.</param>
        internal void FormatCell(int row, int column, string numberFormat) {
            if (TryDeferNumberFormat(row, column, numberFormat)) return;
            WriteCellStyle(row, column, cell => FormatCellCore(cell, row, column, numberFormat));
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

                Cell? cell = FindSnapshotCell(row, column, out ExcelStoredCell? compact);
                if (compact is { } stored) return TryReadStoredCellText(stored, sharedStrings, out text);
                if (cell == null) return false;
                // Resolve shared string if needed
                if (cell.DataType != null && cell.DataType.Value == DocumentFormat.OpenXml.Spreadsheet.CellValues.SharedString) {
                    if (TryParseCellTextSharedStringIndex(cell.InnerText, out int ssid)) {
                        string? sharedText = (sharedStrings ?? BuildCellTextSharedStringSnapshot()).Get(ssid);
                        if (sharedText != null) {
                            text = sharedText;
                            return true;
                        }

                        return false;
                    }
                }
                text = GetCellText(cell);
                if (string.IsNullOrEmpty(text) && cell.CellFormula != null && cell.CellValue == null && cell.InlineString == null) {
                    text = cell.CellFormula.Text ?? string.Empty;
                }

                return cell.CellValue != null || cell.InlineString != null || !string.IsNullOrEmpty(text);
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
                Cell? cell = FindSnapshotCell(row, column, out ExcelStoredCell? compact);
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
                sharedStrings = BuildCellTextSharedStringSnapshot();
            } catch {
                return snapshots;
            }

            // One walk over the rows finds each requested row, so gaps cost nothing; the first row with an index wins,
            // as a single-cell lookup finds it.
            var rows = new Row?[snapshots.Length];
            SheetData? sheetData = WorksheetRoot.GetFirstChild<SheetData>();
            int previousRowIndex = 0;
            for (OpenXmlElement? child = sheetData?.FirstChild; child != null; child = child.NextSibling()) {
                if (child is not Row row) continue;
                int rowIndex = ExcelWorksheetCoordinates.GetRowIndex(OfficeXmlNode.FromSdk(row), ref previousRowIndex);
                if (rowIndex >= firstRow && rowIndex <= lastRow && rows[rowIndex - firstRow] == null) rows[rowIndex - firstRow] = row;
            }

            for (int i = 0; i < snapshots.Length; i++) {
                if (rows[i] == null) continue;
                try {
                    Cell? cell = FindSnapshotCell(rows[i], firstRow + i, column, out ExcelStoredCell? compact);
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
                text = cell.Type == ExcelStoredCellType.String ? Utilities.ExcelSanitizer.DecodeXString(value) : value;
            }

            return true;
        }

        /// <summary>
        /// Builds the value metadata of an existing cell, or null when it carries no value, inline string or formula.
        /// Bulk reads pass their shared-string snapshot and a cache of which styles format dates.
        /// </summary>
        private ExcelNativeCellValueInfo? CreateCellValueSnapshot(
            Cell? cell, ExcelStoredCell? compact, SharedStringCache? sharedStrings, Dictionary<uint, bool>? dateStyles) {
            if (compact is { } stored) {
                if (stored.Value == null) return null;
                TryReadStoredCellText(stored, sharedStrings, out string text);
                var type = stored.Type switch {
                    ExcelStoredCellType.SharedString => (ExcelCellValueType?)ExcelCellValueType.SharedString,
                    ExcelStoredCellType.String => ExcelCellValueType.String,
                    ExcelStoredCellType.Number => ExcelCellValueType.Number,
                    ExcelStoredCellType.Boolean => ExcelCellValueType.Boolean,
                    ExcelStoredCellType.Error => ExcelCellValueType.Error,
                    _ => null
                };
                return CreateCellValueSnapshot(text, stored.Value, null, type, stored.HasStyle ? stored.Style : 0U, dateStyles);
            }

            if (cell == null) return null;
            string resolved = GetCellText(cell, sharedStrings);
            string? value = cell.CellValue?.InnerText;
            string? formula = cell.CellFormula is { } expression ? expression.Text ?? string.Empty : null;
            bool hasInline = cell.InlineString != null;
            if (value == null && !hasInline && string.IsNullOrEmpty(resolved)) {
                resolved = formula ?? string.Empty;
                if (resolved.Length == 0) return null;
            }
            return CreateCellValueSnapshot(resolved, value, formula, cell.DataType?.Value.ToOfficeEnum(),
                cell.StyleIndex?.Value ?? 0U, dateStyles);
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

        private void ApplyAutomaticCellFormatting(Cell cell, object? value, bool wroteNumber) {
            if (!RequiresAutomaticCellFormatting(value, wroteNumber)) {
                return;
            }

            // Automatically apply date format for DateTime values
            // Using Excel's built-in date format code 14 (invariant short date)
            if (wroteNumber && (value is DateTime || value is DateTimeOffset)) {
                ApplyBuiltInNumberFormat(cell, 14);
            }

            if (value is TimeSpan) {
                // Built-in format 46 renders durations using the invariant [h]:mm:ss pattern
                ApplyBuiltInNumberFormat(cell, 46);
            }

            // Enable wrap text when value contains new lines so Excel renders multiple lines correctly
            if (value is string s && (s.Contains("\n") || s.Contains("\r"))) {
                ApplyWrapText(cell);
            }
        }

        private static bool RequiresAutomaticCellFormatting(object? value, bool wroteNumber) {
            return (wroteNumber && (value is DateTime || value is DateTimeOffset))
                || value is TimeSpan
                || value is string s && (s.Contains("\n") || s.Contains("\r"));
        }

        private void ApplyAutomaticCellFormattingForAppendedCell(
            Cell cell,
            object? value,
            bool wroteNumber,
            uint baseStyleIndex,
            ref Dictionary<uint, uint>? dateStyleIndexes,
            ref Dictionary<uint, uint>? durationStyleIndexes,
            ref Dictionary<uint, uint>? wrapStyleIndexes) {
            if (wroteNumber && (value is DateTime || value is DateTimeOffset)) {
                cell.StyleIndex = GetOrAddBuiltInNumberFormatStyleIndex(ref dateStyleIndexes, baseStyleIndex, 14);
                return;
            }

            if (value is TimeSpan) {
                cell.StyleIndex = GetOrAddBuiltInNumberFormatStyleIndex(ref durationStyleIndexes, baseStyleIndex, 46);
                return;
            }

            if (value is string s && (s.Contains("\n") || s.Contains("\r"))) {
                cell.StyleIndex = GetOrAddWrapTextStyleIndex(ref wrapStyleIndexes, baseStyleIndex);
            }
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

        private uint GetOrCreateBuiltInNumberFormatStyleIndex(uint baseStyleIndex, uint builtInFormatId) {
            var workbookPart = _excelDocument.WorkbookPartRoot ?? throw new InvalidOperationException("WorkbookPart is null");
            WorkbookStylesPart? stylesPart = GetKnownStylesPart();
            if (stylesPart == null) {
                stylesPart = workbookPart.AddNewPart<WorkbookStylesPart>();
            }

            Stylesheet stylesheet = stylesPart.Stylesheet ??= new Stylesheet();
            EnsureDefaultStylePrimitives(stylesheet);

            var newFormat = GetBaseCellFormat(stylesheet, baseStyleIndex);
            newFormat.NumberFormatId = builtInFormatId;
            newFormat.ApplyNumberFormat = true;
            uint index = AppendOrReuseCellFormat(stylesheet, newFormat);
            SaveStylesheet(stylesPart);
            return index;
        }

        private uint GetOrCreateWrapTextStyleIndex(uint baseStyleIndex) {
            var workbookPart = _excelDocument.WorkbookPartRoot ?? throw new InvalidOperationException("WorkbookPart is null");
            WorkbookStylesPart? stylesPart = GetKnownStylesPart();
            if (stylesPart == null) {
                stylesPart = workbookPart.AddNewPart<WorkbookStylesPart>();
            }

            Stylesheet stylesheet = stylesPart.Stylesheet ??= new Stylesheet();
            EnsureDefaultStylePrimitives(stylesheet);

            var newFormat = GetBaseCellFormat(stylesheet, baseStyleIndex);
            var alignment = newFormat.Alignment != null
                ? (Alignment)newFormat.Alignment.CloneNode(true)
                : new Alignment();
            alignment.WrapText = true;
            newFormat.Alignment = alignment;
            newFormat.ApplyAlignment = true;
            uint index = AppendOrReuseCellFormat(stylesheet, newFormat);
            SaveStylesheet(stylesPart);
            return index;
        }

        private void ApplyWrapText(Cell cell, bool wrapText = true) {
            var workbookPart = _excelDocument.WorkbookPartRoot ?? throw new InvalidOperationException("WorkbookPart is null");
            WorkbookStylesPart? stylesPart = GetKnownStylesPart();
            if (stylesPart == null) {
                stylesPart = workbookPart.AddNewPart<WorkbookStylesPart>();
            }

            Stylesheet stylesheet = stylesPart.Stylesheet ??= new Stylesheet();
            EnsureDefaultStylePrimitives(stylesheet);

            ApplyDerivedCellFormat(stylesPart, stylesheet, cell, wrapText ? "wrap" : "no-wrap", null, () => {
                ApplyCellFormatOverride(stylesheet, cell, format => {
                    var alignment = format.Alignment ?? new Alignment();
                    alignment.WrapText = wrapText ? true : null;
                    format.Alignment = alignment;
                    format.ApplyAlignment = true;
                });
            });
        }

        /// <summary>
        /// Enables WrapText for every cell in a column within a given row range. The cells are styled in one style
        /// batch, so the stylesheet is searched through an index and saved once for the whole range.
        /// </summary>
        /// <param name="fromRow">The first 1-based row index in the range.</param>
        /// <param name="toRow">The last 1-based row index in the range.</param>
        /// <param name="column">The 1-based column index whose cells should wrap.</param>
        internal void WrapCells(int fromRow, int toRow, int column) {
            if (fromRow < 1 || toRow < fromRow || column < 1) return;
            WriteLockConditional(() => {
                using (BeginStyleBatch()) {
                    for (int r = fromRow; r <= toRow; r++) {
                        ApplyWrapText(r, column);
                    }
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
            if (TryDeferCellStyle(row, column, ExcelStyleOperation.HorizontalAlignment(alignment))) return;
            WriteCellStyle(row, column, cell => {
                var workbookPart = _excelDocument.WorkbookPartRoot ?? throw new InvalidOperationException("WorkbookPart is null");
                var stylesPart = GetKnownStylesPart() ?? workbookPart.AddNewPart<WorkbookStylesPart>();
                var stylesheet = stylesPart.Stylesheet ??= new Stylesheet();
                EnsureDefaultStylePrimitives(stylesheet);

                ApplyCellFormatOverride(stylesheet, cell, format => {
                    var existingAlignment = format.Alignment != null
                        ? (Alignment)format.Alignment.CloneNode(true)
                        : new Alignment();
                    existingAlignment.Horizontal = alignment.ToOpenXml();
                    format.Alignment = existingAlignment;
                    format.ApplyAlignment = true;
                });

                SaveStylesheet(stylesPart);
            });
        }

        internal void CellLayout(int row, int column, ExcelHorizontalAlignment? horizontal,
            ExcelVerticalAlignment? vertical, bool? wrap,
            Dictionary<(uint BaseStyle, ExcelHorizontalAlignment? Horizontal,
                ExcelVerticalAlignment? Vertical, bool? Wrap), uint> styleIndexes) {
            if (!horizontal.HasValue && !vertical.HasValue && !wrap.HasValue) return;
            WriteCellStyle(row, column, cell => {
                uint baseStyle = cell.StyleIndex?.Value ?? 0U;
                var key = (baseStyle, horizontal, vertical, wrap);
                if (!styleIndexes.TryGetValue(key, out uint styleIndex)) {
                    WorkbookPart workbookPart = _excelDocument.WorkbookPartRoot
                        ?? throw new InvalidOperationException("WorkbookPart is null");
                    WorkbookStylesPart stylesPart = GetKnownStylesPart()
                        ?? workbookPart.AddNewPart<WorkbookStylesPart>();
                    Stylesheet stylesheet = stylesPart.Stylesheet ??= new Stylesheet();
                    EnsureDefaultStylePrimitives(stylesheet);
                    CellFormat format = GetBaseCellFormat(stylesheet, baseStyle);
                    Alignment alignment = format.Alignment != null
                        ? (Alignment)format.Alignment.CloneNode(true) : new Alignment();
                    if (horizontal.HasValue) alignment.Horizontal = horizontal.Value.ToOpenXml();
                    if (vertical.HasValue) alignment.Vertical = vertical.Value.ToOpenXml();
                    if (wrap.HasValue) alignment.WrapText = wrap.Value ? true : null;
                    format.Alignment = alignment;
                    format.ApplyAlignment = true;
                    styleIndex = AppendOrReuseCellFormat(stylesheet, format);
                    styleIndexes.Add(key, styleIndex);
                    SaveStylesheet(stylesPart);
                }
                cell.StyleIndex = styleIndex;
            });
        }

        /// <summary>
        /// Sets or clears shrink-to-fit text alignment on a single cell.
        /// </summary>
        /// <param name="row">The 1-based row index of the cell to align.</param>
        /// <param name="column">The 1-based column index of the cell to align.</param>
        /// <param name="shrinkToFit">Whether cell text should shrink horizontally to fit.</param>
        internal void CellShrinkToFit(int row, int column, bool shrinkToFit = true) {
            if (TryDeferCellStyle(row, column, ExcelStyleOperation.Flagged(ExcelStyleOperationKind.ShrinkToFit, shrinkToFit))) return;
            WriteCellStyle(row, column, cell => {
                var workbookPart = _excelDocument.WorkbookPartRoot ?? throw new InvalidOperationException("WorkbookPart is null");
                var stylesPart = GetKnownStylesPart() ?? workbookPart.AddNewPart<WorkbookStylesPart>();
                var stylesheet = stylesPart.Stylesheet ??= new Stylesheet();
                EnsureDefaultStylePrimitives(stylesheet);

                ApplyCellFormatOverride(stylesheet, cell, format => {
                    var existingAlignment = format.Alignment != null
                        ? (Alignment)format.Alignment.CloneNode(true)
                        : new Alignment();
                    existingAlignment.ShrinkToFit = shrinkToFit;
                    format.Alignment = existingAlignment;
                    format.ApplyAlignment = true;
                });

                SaveStylesheet(stylesPart);
            });
        }

        /// <summary>
        /// Applies Excel text rotation to a single cell.
        /// </summary>
        /// <param name="row">The 1-based row index of the cell to align.</param>
        /// <param name="column">The 1-based column index of the cell to align.</param>
        /// <param name="rotation">Open XML text rotation value. Use 0-90 for upward rotation, 91-180 for downward rotation, or 255 for stacked vertical text.</param>
        internal void CellTextRotation(int row, int column, int rotation) {
            if ((rotation < 0 || rotation > 180) && rotation != 255) {
                throw new ArgumentOutOfRangeException(nameof(rotation), "Text rotation must be between 0 and 180, or 255 for stacked vertical text.");
            }

            if (TryDeferCellStyle(row, column, ExcelStyleOperation.TextRotation(rotation))) return;
            WriteCellStyle(row, column, cell => {
                var workbookPart = _excelDocument.WorkbookPartRoot ?? throw new InvalidOperationException("WorkbookPart is null");
                var stylesPart = GetKnownStylesPart() ?? workbookPart.AddNewPart<WorkbookStylesPart>();
                var stylesheet = stylesPart.Stylesheet ??= new Stylesheet();
                EnsureDefaultStylePrimitives(stylesheet);

                ApplyCellFormatOverride(stylesheet, cell, format => {
                    var existingAlignment = format.Alignment != null
                        ? (Alignment)format.Alignment.CloneNode(true)
                        : new Alignment();
                    existingAlignment.TextRotation = (UInt32Value)(uint)rotation;
                    format.Alignment = existingAlignment;
                    format.ApplyAlignment = true;
                });

                SaveStylesheet(stylesPart);
            });
        }

        /// <summary>
        /// Applies a vertical alignment to a single cell.
        /// </summary>
        /// <param name="row">The 1-based row index of the cell to align.</param>
        /// <param name="column">The 1-based column index of the cell to align.</param>
        /// <param name="alignment">The vertical alignment value to apply.</param>
        internal void CellVerticalAlign(int row, int column, ExcelVerticalAlignment alignment) {
            if (TryDeferCellStyle(row, column, ExcelStyleOperation.VerticalAlignment(alignment))) return;
            WriteCellStyle(row, column, cell => {
                var workbookPart = _excelDocument.WorkbookPartRoot ?? throw new InvalidOperationException("WorkbookPart is null");
                var stylesPart = GetKnownStylesPart() ?? workbookPart.AddNewPart<WorkbookStylesPart>();
                var stylesheet = stylesPart.Stylesheet ??= new Stylesheet();
                EnsureDefaultStylePrimitives(stylesheet);

                ApplyCellFormatOverride(stylesheet, cell, format => {
                    var existingAlignment = format.Alignment != null
                        ? (Alignment)format.Alignment.CloneNode(true)
                        : new Alignment();
                    existingAlignment.Vertical = alignment.ToOpenXml();
                    format.Alignment = existingAlignment;
                    format.ApplyAlignment = true;
                });

                SaveStylesheet(stylesPart);
            });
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
            WriteCellStyle(row, column, cell => {
                var workbookPart = _excelDocument.WorkbookPartRoot ?? throw new InvalidOperationException("WorkbookPart is null");
                var stylesPart = GetKnownStylesPart() ?? workbookPart.AddNewPart<WorkbookStylesPart>();
                var stylesheet = stylesPart.Stylesheet ??= new Stylesheet();
                EnsureDefaultStylePrimitives(stylesheet);

                var baseFormat = GetBaseCellFormat(stylesheet, cell.StyleIndex?.Value ?? 0U);
                var borderId = GetOrCreateBorderVariant(stylesheet, GetOptionalValue(baseFormat.BorderId), border => SetDiagonalBorder(border, style.ToOpenXml(), color.HasValue ? ExcelColor.ToSpreadsheetColor(color.Value, _excelDocument.ColorTheme) : null, diagonalUp, diagonalDown));
                ApplyCellFormatOverride(stylesheet, cell, format => {
                    format.BorderId = borderId;
                    format.ApplyBorder = true;
                });

                SaveStylesheet(stylesPart);
            });
        }

        /// <summary>
        /// Applies a literal or theme-based font color to a single cell.
        /// </summary>
        /// <param name="row">The 1-based row index of the cell to recolor.</param>
        /// <param name="column">The 1-based column index of the cell to recolor.</param>
        /// <param name="color">The text color; native theme roles remain linked to the workbook theme.</param>
        internal void CellFontColor(int row, int column, OfficeColor color) {
            Color nativeColor = ExcelColor.ToSpreadsheetColor(color, _excelDocument.ColorTheme);
            if (TryDeferCellStyle(row, column, ExcelStyleOperation.FontColor(ExcelStyleColor.From(color, _excelDocument.ColorTheme), color))) return;
            WriteCellStyle(row, column, cell => {
                var workbookPart = _excelDocument.WorkbookPartRoot ?? throw new InvalidOperationException("WorkbookPart is null");
                var stylesPart = GetKnownStylesPart() ?? workbookPart.AddNewPart<WorkbookStylesPart>();
                var stylesheet = stylesPart.Stylesheet ??= new Stylesheet();
                EnsureDefaultStylePrimitives(stylesheet);

                ApplyDerivedCellFormat(stylesPart, stylesheet, cell, "font-color", nativeColor.OuterXml, () => {
                    uint baseIndex = cell.StyleIndex?.Value ?? 0U;
                    var baseFormat = GetBaseCellFormat(stylesheet, baseIndex);
                    var fontId = GetOrCreateFontVariant(stylesheet, GetOptionalValue(baseFormat.FontId), font => SetFontColorElement(font, nativeColor));
                    ApplyCellFormatOverride(stylesheet, cell, format => {
                        format.FontId = fontId;
                        format.ApplyFont = true;
                    });
                });
            });
        }

        private void ApplyFontBold(Cell cell, bool bold) {
            var workbookPart = _excelDocument.WorkbookPartRoot ?? throw new InvalidOperationException("WorkbookPart is null");
            var stylesPart = GetKnownStylesPart();
            if (stylesPart == null)
                stylesPart = workbookPart.AddNewPart<WorkbookStylesPart>();

            var stylesheet = stylesPart.Stylesheet ??= new Stylesheet();
            EnsureDefaultStylePrimitives(stylesheet);

            ApplyDerivedCellFormat(stylesPart, stylesheet, cell, bold ? "bold" : "not-bold", null, () => {
                uint baseIndex = cell.StyleIndex?.Value ?? 0U;
                var baseFormat = GetBaseCellFormat(stylesheet, baseIndex);
                var boldFontId = GetOrCreateFontVariant(stylesheet, GetOptionalValue(baseFormat.FontId), font => SetBold(font, bold));
                ApplyCellFormatOverride(stylesheet, cell, format => {
                    format.FontId = boldFontId;
                    format.ApplyFont = true;
                });
            });
        }

        private void ApplyFontItalic(Cell cell, bool italic) {
            var workbookPart = _excelDocument.WorkbookPartRoot ?? throw new InvalidOperationException("WorkbookPart is null");
            var stylesPart = GetKnownStylesPart();
            if (stylesPart == null)
                stylesPart = workbookPart.AddNewPart<WorkbookStylesPart>();

            var stylesheet = stylesPart.Stylesheet ??= new Stylesheet();
            EnsureDefaultStylePrimitives(stylesheet);

            ApplyDerivedCellFormat(stylesPart, stylesheet, cell, italic ? "italic" : "not-italic", null, () => {
                uint baseIndex = cell.StyleIndex?.Value ?? 0U;
                var baseFormat = GetBaseCellFormat(stylesheet, baseIndex);
                var italicFontId = GetOrCreateFontVariant(stylesheet, GetOptionalValue(baseFormat.FontId), font => SetItalic(font, italic));
                ApplyCellFormatOverride(stylesheet, cell, format => {
                    format.FontId = italicFontId;
                    format.ApplyFont = true;
                });
            });
        }

        private void ApplyFontUnderline(Cell cell, bool underline) {
            var workbookPart = _excelDocument.WorkbookPartRoot ?? throw new InvalidOperationException("WorkbookPart is null");
            var stylesPart = GetKnownStylesPart();
            if (stylesPart == null)
                stylesPart = workbookPart.AddNewPart<WorkbookStylesPart>();

            var stylesheet = stylesPart.Stylesheet ??= new Stylesheet();
            EnsureDefaultStylePrimitives(stylesheet);

            ApplyDerivedCellFormat(stylesPart, stylesheet, cell, underline ? "underline" : "not-underline", null, () => {
                uint baseIndex = cell.StyleIndex?.Value ?? 0U;
                var baseFormat = GetBaseCellFormat(stylesheet, baseIndex);
                var underlineFontId = GetOrCreateFontVariant(stylesheet, GetOptionalValue(baseFormat.FontId), font => SetUnderline(font, underline));
                ApplyCellFormatOverride(stylesheet, cell, format => {
                    format.FontId = underlineFontId;
                    format.ApplyFont = true;
                });
            });
        }

        private void ApplyFontUnderline(Cell cell, ExcelUnderlineStyle underlineStyle) {
            var workbookPart = _excelDocument.WorkbookPartRoot ?? throw new InvalidOperationException("WorkbookPart is null");
            var stylesPart = GetKnownStylesPart() ?? workbookPart.AddNewPart<WorkbookStylesPart>();
            var stylesheet = stylesPart.Stylesheet ??= new Stylesheet();
            EnsureDefaultStylePrimitives(stylesheet);

            uint baseIndex = cell.StyleIndex?.Value ?? 0U;
            var baseFormat = GetBaseCellFormat(stylesheet, baseIndex);
            var fontId = GetOrCreateFontVariant(stylesheet, GetOptionalValue(baseFormat.FontId),
                font => SetUnderline(font, underlineStyle.ToOpenXml()));
            ApplyCellFormatOverride(stylesheet, cell, format => {
                format.FontId = fontId;
                format.ApplyFont = true;
            });
            SaveStylesheet(stylesPart);
        }

        private void ApplyFontStrikethrough(Cell cell, bool strikethrough) {
            var workbookPart = _excelDocument.WorkbookPartRoot ?? throw new InvalidOperationException("WorkbookPart is null");
            var stylesPart = GetKnownStylesPart() ?? workbookPart.AddNewPart<WorkbookStylesPart>();
            var stylesheet = stylesPart.Stylesheet ??= new Stylesheet();
            EnsureDefaultStylePrimitives(stylesheet);

            uint baseIndex = cell.StyleIndex?.Value ?? 0U;
            var baseFormat = GetBaseCellFormat(stylesheet, baseIndex);
            var fontId = GetOrCreateFontVariant(stylesheet, GetOptionalValue(baseFormat.FontId), font => SetStrike(font, strikethrough));
            ApplyCellFormatOverride(stylesheet, cell, format => {
                format.FontId = fontId;
                format.ApplyFont = true;
            });
            SaveStylesheet(stylesPart);
        }

        private void ApplyFontVerticalTextAlignment(Cell cell, ExcelVerticalTextAlignment alignment) {
            var workbookPart = _excelDocument.WorkbookPartRoot ?? throw new InvalidOperationException("WorkbookPart is null");
            var stylesPart = GetKnownStylesPart() ?? workbookPart.AddNewPart<WorkbookStylesPart>();
            var stylesheet = stylesPart.Stylesheet ??= new Stylesheet();
            EnsureDefaultStylePrimitives(stylesheet);

            uint baseIndex = cell.StyleIndex?.Value ?? 0U;
            var baseFormat = GetBaseCellFormat(stylesheet, baseIndex);
            var fontId = GetOrCreateFontVariant(stylesheet, GetOptionalValue(baseFormat.FontId),
                font => SetVerticalTextAlignment(font, alignment.ToOpenXml()));
            ApplyCellFormatOverride(stylesheet, cell, format => {
                format.FontId = fontId;
                format.ApplyFont = true;
            });
            SaveStylesheet(stylesPart);
        }

        private void ApplyFontName(Cell cell, string fontName) {
            var workbookPart = _excelDocument.WorkbookPartRoot ?? throw new InvalidOperationException("WorkbookPart is null");
            var stylesPart = GetKnownStylesPart();
            if (stylesPart == null)
                stylesPart = workbookPart.AddNewPart<WorkbookStylesPart>();

            var stylesheet = stylesPart.Stylesheet ??= new Stylesheet();
            EnsureDefaultStylePrimitives(stylesheet);

            ApplyDerivedCellFormat(stylesPart, stylesheet, cell, "font-name", fontName, () => {
                uint baseIndex = cell.StyleIndex?.Value ?? 0U;
                var baseFormat = GetBaseCellFormat(stylesheet, baseIndex);
                var namedFontId = GetOrCreateFontVariant(stylesheet, GetOptionalValue(baseFormat.FontId), font => SetFontName(font, fontName));
                ApplyCellFormatOverride(stylesheet, cell, format => {
                    format.FontId = namedFontId;
                    format.ApplyFont = true;
                });
            });
        }

        private void ApplyFontSize(Cell cell, double fontSize) {
            var workbookPart = _excelDocument.WorkbookPartRoot ?? throw new InvalidOperationException("WorkbookPart is null");
            var stylesPart = GetKnownStylesPart();
            if (stylesPart == null)
                stylesPart = workbookPart.AddNewPart<WorkbookStylesPart>();

            var stylesheet = stylesPart.Stylesheet ??= new Stylesheet();
            EnsureDefaultStylePrimitives(stylesheet);

            ApplyDerivedCellFormat(stylesPart, stylesheet, cell, "font-size", fontSize.ToString("R", CultureInfo.InvariantCulture), () => {
                uint baseIndex = cell.StyleIndex?.Value ?? 0U;
                var baseFormat = GetBaseCellFormat(stylesheet, baseIndex);
                var fontId = GetOrCreateFontVariant(stylesheet, GetOptionalValue(baseFormat.FontId), font => SetFontSize(font, fontSize));
                ApplyCellFormatOverride(stylesheet, cell, format => {
                    format.FontId = fontId;
                    format.ApplyFont = true;
                });
            });
        }

        private static string NormalizeHexColor(string hex) {
            hex = hex.Trim();
            if (hex.StartsWith("#")) hex = hex.Substring(1);
            if (hex.Length is not (6 or 8) || hex.Any(character => !((character >= '0' && character <= '9')
                || (character >= 'A' && character <= 'F') || (character >= 'a' && character <= 'f'))))
                throw new ArgumentException("A cell color must contain six RGB or eight ARGB hexadecimal digits.", nameof(hex));
            if (hex.Length == 6) return "FF" + hex.ToUpperInvariant();
            return hex.ToUpperInvariant();
        }

        private void ApplyBackground(Cell cell, string hexColor) =>
            ApplyBackground(cell, new Color { Rgb = NormalizeHexColor(hexColor) });

        /// <summary>Applies a solid fill through the shared style cache without flattening theme colors.</summary>
        private void ApplyBackground(Cell cell, Color color) {
            var workbookPart = _excelDocument.WorkbookPartRoot ?? throw new InvalidOperationException("WorkbookPart is null");
            var stylesPart = GetKnownStylesPart();
            if (stylesPart == null)
                stylesPart = workbookPart.AddNewPart<WorkbookStylesPart>();

            var stylesheet = stylesPart.Stylesheet ??= new Stylesheet();
            EnsureDefaultStylePrimitives(stylesheet);

            // Create a fill with a literal color or a native theme slot.
            ApplyDerivedCellFormat(stylesPart, stylesheet, cell, "fill", color.Rgb?.Value ?? color.OuterXml, () => {
                var fill = new Fill(new PatternFill {
                    PatternType = PatternValues.Solid,
                    ForegroundColor = new ForegroundColor { Rgb = color.Rgb, Theme = color.Theme },
                    BackgroundColor = new BackgroundColor { Rgb = color.Rgb, Theme = color.Theme }
                });
                var fillId = GetOrCreateFill(stylesheet, fill);
                ApplyCellFormatOverride(stylesheet, cell, format => {
                    format.FillId = fillId;
                    format.ApplyFill = true;
                });
            });
        }

        private void FillRangeCore(int firstRow, int firstColumn, int lastRow, int lastColumn, string hexColor) {
            var workbookPart = _excelDocument.WorkbookPartRoot ?? throw new InvalidOperationException("WorkbookPart is null");
            var stylesPart = GetKnownStylesPart();
            if (stylesPart == null)
                stylesPart = workbookPart.AddNewPart<WorkbookStylesPart>();

            var stylesheet = stylesPart.Stylesheet ??= new Stylesheet();
            EnsureDefaultStylePrimitives(stylesheet);

            string argb = NormalizeHexColor(hexColor);
            var fill = new Fill(new PatternFill {
                PatternType = PatternValues.Solid,
                ForegroundColor = new ForegroundColor { Rgb = argb },
                BackgroundColor = new BackgroundColor { Rgb = argb }
            });
            uint fillId = GetOrCreateFill(stylesheet, fill);
            var styleIndexes = new Dictionary<uint, uint>();

            for (int row = firstRow; row <= lastRow; row++) {
                for (int column = firstColumn; column <= lastColumn; column++) {
                    Cell cell = GetCell(row, column);
                    uint baseStyleIndex = cell.StyleIndex?.Value ?? 0U;
                    cell.StyleIndex = GetOrAddCellFormatOverride(styleIndexes, stylesheet, baseStyleIndex, format => {
                        format.FillId = fillId;
                        format.ApplyFill = true;
                    });
                }
            }

            SaveStylesheet(stylesPart);
        }

        private void ApplyBuiltInNumberFormat(int row, int column, uint builtInFormatId) {
            Cell cell = GetCell(row, column);
            ApplyBuiltInNumberFormat(cell, builtInFormatId);
        }

        private void ApplyBuiltInNumberFormat(Cell cell, uint builtInFormatId) {
            var workbookPart = _excelDocument.WorkbookPartRoot ?? throw new InvalidOperationException("WorkbookPart is null");
            WorkbookStylesPart? stylesPart = GetKnownStylesPart();
            if (stylesPart == null) {
                stylesPart = workbookPart.AddNewPart<WorkbookStylesPart>();
            }

            Stylesheet stylesheet = stylesPart.Stylesheet ??= new Stylesheet();
            EnsureDefaultStylePrimitives(stylesheet);

            string argument = builtInFormatId switch {
                14U => "14",
                46U => "46",
                _ => builtInFormatId.ToString(CultureInfo.InvariantCulture)
            };
            ApplyDerivedCellFormat(stylesPart, stylesheet, cell, "built-in-number-format", argument, () => {
                ApplyCellFormatOverride(stylesheet, cell, format => {
                    format.NumberFormatId = builtInFormatId;
                    format.ApplyNumberFormat = true;
                });
            });
        }

        private void FormatCellCore(Cell cell, int row, int column, string numberFormat) {
            var workbookPart = _excelDocument.WorkbookPartRoot ?? throw new InvalidOperationException("WorkbookPart is null");
            WorkbookStylesPart stylesPart = GetKnownStylesPart() ?? workbookPart.AddNewPart<WorkbookStylesPart>();

            Stylesheet stylesheet = stylesPart.Stylesheet ??= new Stylesheet();
            EnsureDefaultStylePrimitives(stylesheet);

            ApplyDerivedCellFormat(stylesPart, stylesheet, cell, "number-format", numberFormat, () => {
                uint numberFormatId = GetOrCreateNumberFormatId(stylesheet, numberFormat);
                ApplyCellFormatOverride(stylesheet, cell, format => {
                    format.NumberFormatId = numberFormatId;
                    format.ApplyNumberFormat = true;
                });
            });
            ClearHeaderCacheForCellMutation(row, column);
        }

        private void FormatRangeCore(int firstRow, int firstColumn, int lastRow, int lastColumn, string numberFormat) {
            var workbookPart = _excelDocument.WorkbookPartRoot ?? throw new InvalidOperationException("WorkbookPart is null");
            WorkbookStylesPart? stylesPart = GetKnownStylesPart();
            if (stylesPart == null) {
                stylesPart = workbookPart.AddNewPart<WorkbookStylesPart>();
            }

            Stylesheet stylesheet = stylesPart.Stylesheet ??= new Stylesheet();
            EnsureDefaultStylePrimitives(stylesheet);

            uint numberFormatId = GetOrCreateNumberFormatId(stylesheet, numberFormat);
            var styleIndexes = new Dictionary<uint, uint>();

            for (int row = firstRow; row <= lastRow; row++) {
                for (int column = firstColumn; column <= lastColumn; column++) {
                    Cell cell = GetCell(row, column);
                    uint baseStyleIndex = cell.StyleIndex?.Value ?? 0U;
                    cell.StyleIndex = GetOrAddCellFormatOverride(styleIndexes, stylesheet, baseStyleIndex, format => {
                        format.NumberFormatId = numberFormatId;
                        format.ApplyNumberFormat = true;
                    });
                }
            }

            SaveStylesheet(stylesPart);
            ClearHeaderCacheForCellMutation(firstRow, firstColumn);
            if (lastColumn != firstColumn) ClearHeaderCacheForCellMutation(firstRow, lastColumn);
        }

    }
}
