namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        /// <summary>
        /// Applies a two-color linear gradient background to a single cell. Native theme roles remain linked to the workbook theme.
        /// </summary>
        /// <param name="row">The 1-based row index of the cell to fill.</param>
        /// <param name="column">The 1-based column index of the cell to fill.</param>
        /// <param name="fromColor">The gradient start color as a literal or theme role.</param>
        /// <param name="toColor">The gradient end color as a literal or theme role.</param>
        /// <param name="degree">The linear gradient angle in degrees.</param>
        internal void CellGradientBackground(int row, int column, OfficeColor fromColor, OfficeColor toColor, double degree = 0) {
            WriteLockConditional(() => {
                FillRangeGradientCore(row, column, row, column, fromColor, toColor, degree);
            });
        }

        /// <summary>
        /// Applies a two-color linear gradient fill to every cell in the range.
        /// </summary>
        /// <param name="a1Range">The A1 range to fill.</param>
        /// <param name="fromColor">The gradient start color as a literal or theme role.</param>
        /// <param name="toColor">The gradient end color as a literal or theme role.</param>
        /// <param name="degree">The linear gradient angle in degrees.</param>
        internal void FillRangeGradient(string a1Range, OfficeColor fromColor, OfficeColor toColor, double degree = 0) {
            var (r1, c1, r2, c2) = ExcelA1.ParseRange(a1Range);

            if (!_excelDocument.IsMaterializingDeferredDataSetImport) {
                MaterializeDeferredDataSetImportIfNeeded();
            }

            WriteLock(() => FillRangeGradientCore(r1, c1, r2, c2, fromColor, toColor, degree));
        }

        private void FillRangeGradientCore(int firstRow, int firstColumn, int lastRow, int lastColumn,
            OfficeColor fromColor, OfficeColor toColor, double degree) {
            OfficeTheme theme = _excelDocument.EffectiveCreationTheme;
            ExcelStyleColor start = ExcelStyleColor.From(fromColor, theme);
            ExcelStyleColor end = ExcelStyleColor.From(toColor, theme);
            OfficeXmlNode fill = default;
            ApplyStyleToRange(firstRow, firstColumn, lastRow, lastColumn, (styles, index) => {
                if (fill.IsNone) fill = styles.GradientFill(start, end, degree);
                return styles.DeriveFill(index, fill);
            });
        }
    }
}
