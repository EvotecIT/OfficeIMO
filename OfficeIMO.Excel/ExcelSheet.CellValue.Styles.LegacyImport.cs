using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Excel.OpenXml;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel.LegacyXls.Model;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        /// <summary>
        /// Creates or reuses an Open XML cell format for a parsed legacy XLS XF record.
        /// </summary>
        internal uint GetOrCreateLegacyCellFormatStyleIndex(LegacyXlsWorkbook workbook, LegacyXlsCellFormat format) {
            ArgumentNullException.ThrowIfNull(workbook);
            ArgumentNullException.ThrowIfNull(format);

            if (!_excelDocument.IsMaterializingDeferredDataSetImport) {
                MaterializeDeferredDataSetImportIfNeeded();
            }

            uint styleIndex = 0U;
            WriteLockConditional(() => {
                styleIndex = _excelDocument.EditWorkbookStyles(styles => styles.GetOrCreateLegacyCellFormat(workbook, format));
            });
            return styleIndex;
        }

        /// <summary>
        /// Writes an imported legacy XLS error value as an Open XML error cell.
        /// </summary>
        internal void SetLegacyErrorCellValue(int row, int column, string errorText) {
            SetErrorCellValue(row, column, errorText);
        }

        /// <summary>
        /// Writes a native Excel error value into the specified cell.
        /// </summary>
        /// <param name="row">The 1-based row index.</param>
        /// <param name="column">The 1-based column index.</param>
        /// <param name="errorText">The Excel error literal, such as <c>#DIV/0!</c> or <c>#N/A</c>.</param>
        internal void CellError(int row, int column, string errorText) {
            using var preserveFastSaveState = _excelDocument.PreserveDirectDataSetFastSaveStateForExternalCellMutation(this, row, column);
            SetErrorCellValue(row, column, errorText);
        }

        private void SetErrorCellValue(int row, int column, string errorText) {
            ArgumentException.ThrowIfNullOrWhiteSpace(errorText);

            if (!_excelDocument.IsMaterializingDeferredDataSetImport) {
                MaterializeDeferredDataSetImportIfNeeded();
            }

            WriteLockConditional(() => {
                EnsureCellPayloadWritable(row, column);
                Cell cell = GetCell(row, column);
                ExcelWorksheetScan.SetValueText(cell, errorText);
                cell.DataType = DocumentFormat.OpenXml.Spreadsheet.CellValues.Error;
                ExcelWorksheetScan.RemoveInlineString(cell);
                CompleteCellValueMutation(row, column);
            });
        }

        /// <summary>
        /// Applies an existing style index to a worksheet column definition.
        /// </summary>
        internal void SetColumnStyleIndex(int columnIndex, uint styleIndex, bool save = true) {
            if (columnIndex <= 0) {
                throw new ArgumentOutOfRangeException(nameof(columnIndex), "Column index must be greater than 0.");
            }

            _excelDocument.MaterializeDeferredDataSetImport();
            WriteLock(() => {
                OfficeXmlNode columns = GetWorksheetColumns();
                OfficeXmlNode column = GetOrCreateSingleColumn(columns, columnIndex);
                column.SetUInt32Attribute("style", styleIndex);
                ReorderColumns(columns);
                if (save) {
                    ExcelPartRef.WorksheetForMetadata(this).SaveRoot();
                }
            });
        }

        /// <summary>
        /// Applies an existing style index to a worksheet row definition.
        /// </summary>
        internal void SetRowStyleIndex(int rowIndex, uint styleIndex, bool save = true) {
            if (rowIndex <= 0) {
                throw new ArgumentOutOfRangeException(nameof(rowIndex), "Row index must be greater than 0.");
            }

            _excelDocument.MaterializeDeferredDataSetImport();
            WriteLock(() => {
                SheetData sheetData = GetOrCreateSheetData();
                Row row = GetOrCreateRowElement(sheetData, rowIndex);
                row.StyleIndex = styleIndex;
                row.CustomFormat = true;
                if (save) {
                    WorksheetRoot.Save();
                }
            });
        }

        /// <summary>
        /// Applies an existing style index to a worksheet cell.
        /// </summary>
        internal void SetCellStyleIndex(int row, int column, uint styleIndex, bool save = true) {
            if (row <= 0) {
                throw new ArgumentOutOfRangeException(nameof(row), "Row index must be greater than 0.");
            }

            if (column <= 0) {
                throw new ArgumentOutOfRangeException(nameof(column), "Column index must be greater than 0.");
            }

            if (!_excelDocument.IsMaterializingDeferredDataSetImport) {
                MaterializeDeferredDataSetImportIfNeeded();
            }

            WriteLockConditional(() => {
                Cell cell = GetCell(row, column);
                cell.StyleIndex = styleIndex;
                ClearHeaderCacheForCellMutation(row, column);
                if (save) {
                    WorksheetRoot.Save();
                }
            });
        }

        /// <summary>
        /// Applies a built-in Excel number format id while preserving existing style facets on the target cell.
        /// Used by importers that already resolved a legacy or external format to an Excel built-in id.
        /// </summary>
        internal void FormatCellBuiltInNumberFormat(int row, int column, uint builtInFormatId) =>
            ApplyImportedCellStyle(row, column, (styles, index) => styles.DeriveNumberFormat(index, builtInFormatId));

        /// <summary>
        /// Applies only the supplied font facets while preserving existing cell style facets.
        /// Null values leave the corresponding font facet unchanged.
        /// </summary>
        internal void FormatCellFont(
            int row,
            int column,
            string? fontName,
            double? fontSize,
            string? fontColor,
            bool? bold,
            bool? italic,
            bool? underline,
            bool? strike = null,
            UnderlineValues? underlineStyle = null,
            VerticalAlignmentRunValues? verticalTextAlignment = null,
            byte? fontFamily = null,
            byte? fontCharacterSet = null,
            bool? outline = null,
            bool? shadow = null,
            bool? condense = null,
            bool? extend = null) =>
            ApplyImportedCellStyle(row, column, (styles, index) => styles.DeriveFont(index, font =>
                ExcelStylesheet.SetImportedFontFacets(font, fontName, fontSize, NormalizeImportedStyleColor(fontColor),
                    bold, italic, underline, strike, StyleToken(underlineStyle), StyleToken(verticalTextAlignment),
                    fontFamily, fontCharacterSet, outline, shadow, condense, extend)));

        /// <summary>
        /// Applies only the supplied alignment facets while preserving existing cell style facets.
        /// Null alignment values leave the corresponding alignment facet unchanged.
        /// </summary>
        internal void FormatCellAlignment(
            int row,
            int column,
            HorizontalAlignmentValues? horizontalAlignment,
            VerticalAlignmentValues? verticalAlignment,
            bool? wrapText,
            uint? textRotation = null,
            uint? indent = null,
            bool? shrinkToFit = null,
            uint? readingOrder = null) =>
            ApplyImportedCellStyle(row, column, (styles, index) => styles.DeriveAlignment(index, alignment =>
                ExcelStylesheet.SetImportedAlignmentFacets(alignment, StyleToken(horizontalAlignment), StyleToken(verticalAlignment),
                    wrapText, textRotation, indent, shrinkToFit, readingOrder)));

        /// <summary>
        /// Applies a cell fill pattern while preserving existing cell style facets.
        /// Null colors leave the corresponding fill color unset.
        /// </summary>
        internal void FormatCellFill(
            int row,
            int column,
            PatternValues pattern,
            string? foregroundColor,
            string? backgroundColor) =>
            ApplyImportedCellStyle(row, column, (styles, index) => styles.DeriveFill(index,
                styles.CreateImportedFill(((IEnumValue)pattern).Value, NormalizeImportedStyleColor(foregroundColor), NormalizeImportedStyleColor(backgroundColor))));

        /// <summary>
        /// Applies side-specific border facets while preserving existing cell style facets.
        /// Null border styles leave the corresponding side unchanged.
        /// </summary>
        internal void FormatCellBorder(
            int row,
            int column,
            BorderStyleValues? leftStyle,
            string? leftColor,
            BorderStyleValues? rightStyle,
            string? rightColor,
            BorderStyleValues? topStyle,
            string? topColor,
            BorderStyleValues? bottomStyle,
            string? bottomColor,
            BorderStyleValues? diagonalStyle,
            string? diagonalColor,
            bool diagonalUp,
            bool diagonalDown) =>
            ApplyImportedCellStyle(row, column, (styles, index) => styles.DeriveBorder(index, border => {
                SetImportedBorderSide(border, "left", leftStyle, leftColor);
                SetImportedBorderSide(border, "right", rightStyle, rightColor);
                SetImportedBorderSide(border, "top", topStyle, topColor);
                SetImportedBorderSide(border, "bottom", bottomStyle, bottomColor);
                if (diagonalStyle.HasValue && (diagonalUp || diagonalDown)) {
                    SetImportedBorderSide(border, "diagonal", diagonalStyle, diagonalColor);
                    ExcelStylesheet.SetImportedBorderDiagonals(border, diagonalUp, diagonalDown);
                }
            }));

        /// <summary>
        /// Applies cell protection facets while preserving existing cell style facets.
        /// </summary>
        internal void FormatCellProtection(int row, int column, bool locked, bool formulaHidden) =>
            ApplyImportedCellStyle(row, column, (styles, index) => styles.DeriveCellFormat(index,
                format => ExcelStylesheet.SetImportedProtection(format, locked, formulaHidden)));

        /// <summary>
        /// Applies the Open XML quote-prefix style flag while preserving existing cell style facets.
        /// </summary>
        internal void FormatCellQuotePrefix(int row, int column, bool quotePrefix) =>
            ApplyImportedCellStyle(row, column, (styles, index) => styles.DeriveCellFormat(index,
                format => format.SetBooleanAttribute("quotePrefix", quotePrefix)));

        private void ApplyImportedCellStyle(int row, int column, Func<ExcelStylesheet, uint, uint> derive) {
            if (!_excelDocument.IsMaterializingDeferredDataSetImport) {
                MaterializeDeferredDataSetImportIfNeeded();
            }

            WriteLockConditional(() => {
                Cell cell = GetCell(row, column);
                uint baseStyle = cell.StyleIndex?.Value ?? 0U;
                cell.StyleIndex = _excelDocument.EditWorkbookStyles(styles => derive(styles, baseStyle));
            });
        }

        private static void SetImportedBorderSide(OfficeXmlNode border, string side, BorderStyleValues? style, string? color) {
            if (style.HasValue) {
                string? argb = NormalizeImportedStyleColor(color);
                ExcelStylesheet.SetBorderSide(border, side, ((IEnumValue)style.Value).Value, argb == null ? null : new ExcelStyleColor("rgb", argb));
            }
        }

        private static string? NormalizeImportedStyleColor(string? color) =>
            string.IsNullOrWhiteSpace(color) ? null : NormalizeHexColor(color!);

        private static string? StyleToken<T>(T? value) where T : struct, IEnumValue => value.HasValue ? value.Value.Value : null;
    }
}
