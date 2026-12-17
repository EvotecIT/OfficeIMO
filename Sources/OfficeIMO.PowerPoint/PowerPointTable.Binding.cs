namespace OfficeIMO.PowerPoint {
    public partial class PowerPointTable {

        /// <summary>
        ///     Binds data to the table, expanding rows/columns as needed.
        /// </summary>
        public void Bind<T>(IEnumerable<T> data, IEnumerable<PowerPointTableColumn<T>> columns,
            bool includeHeaderRow = true, int startRow = 0, int startColumn = 0) {
            ArgumentNullException.ThrowIfNull(data);
            ArgumentNullException.ThrowIfNull(columns);
            ArgumentOutOfRangeException.ThrowIfNegative(startRow);
            ArgumentOutOfRangeException.ThrowIfNegative(startColumn);

            var items = data.ToList();
            var columnList = columns.ToList();
            if (columnList.Count == 0) {
                throw new ArgumentException("At least one column is required.", nameof(columns));
            }

            int requiredRows = items.Count + (includeHeaderRow ? 1 : 0);
            int requiredColumns = columnList.Count;

            while (RowCount < startRow + requiredRows) {
                AddRow();
            }
            while (ColumnCount < startColumn + requiredColumns) {
                AddColumn();
            }

            int rowIndex = startRow;
            if (includeHeaderRow) {
                for (int c = 0; c < columnList.Count; c++) {
                    GetCell(rowIndex, startColumn + c).Text = columnList[c].Header;
                }
                rowIndex++;
            }

            foreach (var item in items) {
                for (int c = 0; c < columnList.Count; c++) {
                    object? value = columnList[c].ValueSelector(item);
                    string text = OfficeIMO.OfficeRoundTripNumberText.FormatObject(value, System.Globalization.CultureInfo.InvariantCulture) ?? string.Empty;
                    GetCell(rowIndex, startColumn + c).Text = text;
                }
                rowIndex++;
            }
        }
    }
}
