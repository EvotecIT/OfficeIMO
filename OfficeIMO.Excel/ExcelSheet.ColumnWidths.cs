namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        /// <summary>
        /// Applies positive custom widths together and saves the worksheet XML once.
        /// Existing column styles, visibility and outline metadata are preserved.
        /// </summary>
        /// <param name="columnWidths">Widths keyed by 1-based column index. Widths above 255 are clamped.</param>
        /// <exception cref="ArgumentNullException">The width map is null.</exception>
        /// <exception cref="ArgumentOutOfRangeException">An index is outside the worksheet or a width is non-positive or non-finite.</exception>
        public void SetColumnWidths(IReadOnlyDictionary<int, ExcelColumnWidth> columnWidths) {
            ArgumentNullException.ThrowIfNull(columnWidths);
            KeyValuePair<int, ExcelColumnWidth>[] selected = columnWidths.ToArray();
            if (selected.Length == 0) return;

            var indexes = new int[selected.Length];
            var widths = new double[selected.Length];
            bool increasing = true;
            int previous = 0;
            for (int i = 0; i < selected.Length; i++) {
                int index = selected[i].Key;
                double width = selected[i].Value.ToCharacters(this);
                if (index < 1 || index > ExcelA1.MaxColumns || width <= 0D
                    || double.IsNaN(width) || double.IsInfinity(width)) {
                    throw new ArgumentOutOfRangeException(nameof(columnWidths),
                        "Column indexes must be within the worksheet and widths must be positive and finite.");
                }
                indexes[i] = index;
                widths[i] = width;
                increasing &= index > previous;
                previous = index;
            }
            if (!increasing) Array.Sort(indexes, widths);

            _excelDocument.MaterializeDeferredDataSetImport();
            WriteLock(() => SetColumnWidthsCore(indexes, widths, bestFit: false));
        }
    }
}
