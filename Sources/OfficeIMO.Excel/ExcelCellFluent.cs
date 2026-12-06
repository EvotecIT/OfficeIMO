namespace OfficeIMO.Excel {
    // Written by hand so Value(bool) gets no argumentless form: beside the string, number and date overloads, a bare Value()
    // would read as setting the cell to true.
    public static partial class ExcelCellFluent {
        /// <summary>Sets the cell value to a boolean.</summary>
        /// <param name="excelCell">The cell.</param>
        /// <param name="value">The value.</param>
        /// <returns>The same cell.</returns>
        public static ExcelCell Value(this ExcelCell excelCell, bool value) => excelCell.SetValue(value);
    }
}
