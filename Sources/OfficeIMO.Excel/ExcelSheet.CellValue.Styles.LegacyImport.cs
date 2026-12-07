using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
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
                styleIndex = ExcelStylesheet.CanAppendLegacyCellFormat(workbook, format)
                    ? _excelDocument.EditCellStyles(styles => styles.GetOrCreateLegacyCellFormat(workbook, format))
                    : _excelDocument.EditWorkbookStyles(styles => styles.GetOrCreateLegacyCellFormat(workbook, format));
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
                ExcelGridCell cell = GetCell(row, column);
                ExcelWorksheetScan.SetValueText(cell, errorText);
                cell.ValueType = ExcelCellValueType.Error;
                ExcelWorksheetScan.RemoveInlineString(cell);
                CompleteCellValueMutation(row, column);
            });
        }

        /// <summary>
        /// Writes one legacy COLINFO range as a single column definition. Ranges that overlap an existing definition
        /// fall back to per-column edits so earlier settings are kept.
        /// </summary>
        internal void SetLegacyColumnRange(int firstColumn, int lastColumn, double width, bool hidden,
            byte outlineLevel, bool collapsed, uint styleIndex) {
            if (firstColumn <= 0 || lastColumn < firstColumn || lastColumn > ExcelA1.MaxColumns) {
                throw new ArgumentOutOfRangeException(nameof(firstColumn), "The column range must lie within the worksheet.");
            }
            ValidateDirectOutlineLevel(outlineLevel);
            width = NormalizeColumnWidth(width);
            bool outline = outlineLevel > 0 || collapsed;
            if (width <= 0 && !hidden && !outline && styleIndex == 0U) return;

            _excelDocument.MaterializeDeferredDataSetImport();
            WriteLock(() => {
                OfficeXmlNode columns = GetWorksheetColumns();
                foreach (OfficeXmlNode existing in columns.Children(OfficeXmlNamespaces.SpreadsheetML, "col")) {
                    if (ReadLayoutUInt32(existing, "min") is uint min && min <= (uint)lastColumn
                        && ReadLayoutUInt32(existing, "max") is uint max && max >= (uint)firstColumn) {
                        for (int index = firstColumn; index <= lastColumn; index++) {
                            OfficeXmlNode single = GetOrCreateSingleColumn(columns, index);
                            ApplyLegacyColumn(single, width, hidden, outlineLevel, collapsed, styleIndex);
                            ReorderColumns(columns);
                        }
                        return;
                    }
                }

                OfficeXmlNode column = NewColumn(columns, (uint)firstColumn, (uint)lastColumn);
                if (width <= 0) {
                    double defaultWidth = GetDefaultStoredColumnWidth();
                    column.SetDoubleAttribute("width", defaultWidth);
                    _excelDocument.AssignDefaultColumnWidth(column, defaultWidth);
                }
                ApplyLegacyColumn(AppendColumn(columns, column), width, hidden, outlineLevel, collapsed, styleIndex);
                ReorderColumns(columns);
            });
        }

        private static void ApplyLegacyColumn(OfficeXmlNode column, double width, bool hidden, byte outlineLevel,
            bool collapsed, uint styleIndex) {
            if (width > 0) {
                column.SetDoubleAttribute("width", width);
                column.SetBooleanAttribute("customWidth", true);
                column.SetBooleanAttribute("bestFit", null);
            }
            if (hidden) column.SetBooleanAttribute("hidden", true);
            if (outlineLevel > 0 || collapsed) {
                column.SetUInt32Attribute("outlineLevel", outlineLevel);
                column.SetBooleanAttribute("collapsed", collapsed ? true : (bool?)null);
            }
            if (styleIndex != 0U) column.SetUInt32Attribute("style", styleIndex);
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
                MaterializePendingDirectCellValues();
                ExcelWorksheetGrid sheetData = GetOrCreateSheetData();
                ExcelGridRow row = GetOrCreateRowElement(sheetData, rowIndex);
                row.StyleIndex = styleIndex;
                row.CustomFormat = true;
                if (save) {
                    SaveWorksheetMetadata();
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
                ExcelGridCell cell = GetCell(row, column);
                cell.StyleIndex = styleIndex;
                ClearHeaderCacheForCellMutation(row, column);
                if (save) {
                    SaveWorksheetMetadata();
                }
            });
        }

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
            ExcelUnderlineStyle? underlineStyle = null,
            ExcelVerticalTextAlignment? verticalTextAlignment = null,
            byte? fontFamily = null,
            byte? fontCharacterSet = null,
            bool? outline = null,
            bool? shadow = null,
            bool? condense = null,
            bool? extend = null) {
            string? argb = NormalizeImportedStyleColor(fontColor);
            string? underlineToken = underlineStyle?.ToOpenXmlToken();
            string? verticalToken = verticalTextAlignment?.ToOpenXmlToken();
            if (!string.IsNullOrWhiteSpace(fontName)) {
                ExcelTextValidation.ThrowIfUnpairedSurrogate(fontName, nameof(fontName), "Font name");
            }

            ApplyImportedCellStyle(row, column, (styles, index) => styles.DeriveFont(index, font =>
                ExcelStylesheet.SetImportedFontFacets(font, fontName, fontSize, argb, bold, italic, underline, strike,
                    underlineToken, verticalToken, fontFamily, fontCharacterSet, outline, shadow, condense, extend)));
        }

        /// <summary>
        /// Applies only the supplied alignment facets while preserving existing cell style facets.
        /// Null alignment values leave the corresponding alignment facet unchanged.
        /// </summary>
        internal void FormatCellAlignment(
            int row,
            int column,
            ExcelHorizontalAlignment? horizontalAlignment,
            ExcelVerticalAlignment? verticalAlignment,
            bool? wrapText,
            uint? textRotation = null,
            uint? indent = null,
            bool? shrinkToFit = null,
            uint? readingOrder = null) {
            string? horizontal = horizontalAlignment?.ToOpenXmlToken();
            string? vertical = verticalAlignment?.ToOpenXmlToken();
            ApplyImportedCellStyle(row, column, (styles, index) => styles.DeriveAlignment(index, alignment =>
                ExcelStylesheet.SetImportedAlignmentFacets(alignment, horizontal, vertical,
                    wrapText, textRotation, indent, shrinkToFit, readingOrder)));
        }

        private void ApplyImportedCellStyle(int row, int column, Func<ExcelStylesheet, uint, uint> derive) {
            if (!_excelDocument.IsMaterializingDeferredDataSetImport) {
                MaterializeDeferredDataSetImportIfNeeded();
            }

            WriteLockConditional(() => {
                ExcelGridCell cell = GetCell(row, column);
                uint baseStyle = cell.StyleIndex ?? 0U;
                cell.StyleIndex = _excelDocument.EditCellStyles(styles => derive(styles, baseStyle));
            });
        }

        private static string? NormalizeImportedStyleColor(string? color) =>
            string.IsNullOrWhiteSpace(color) ? null : NormalizeHexColor(color!);
    }
}
