namespace OfficeIMO.Excel.LegacyXls.Model {
    /// <summary>
    /// A what-if data table: the result cells and the input cells Excel substitutes values into ([MS-XLS] 2.4.313, Table).
    /// </summary>
    internal sealed class LegacyXlsDataTable {
        internal LegacyXlsDataTable(string range, int firstRow, int firstColumn, bool alwaysCalculate, bool twoInputs, bool rowInput, string? input1, string? input2) {
            Range = range;
            FirstRow = firstRow;
            FirstColumn = firstColumn;
            AlwaysCalculate = alwaysCalculate;
            TwoInputs = twoInputs;
            RowInput = rowInput;
            Input1 = input1;
            Input2 = input2;
        }

        /// <summary>Gets the A1 range of the result cells.</summary>
        internal string Range { get; }

        /// <summary>Gets the one-based first row of the result cells.</summary>
        internal int FirstRow { get; }

        /// <summary>Gets the one-based first column of the result cells.</summary>
        internal int FirstColumn { get; }

        internal bool AlwaysCalculate { get; }

        /// <summary>Gets whether the table has a row and a column input cell.</summary>
        internal bool TwoInputs { get; }

        /// <summary>Gets whether the input cell of a one-input table is a row input cell.</summary>
        internal bool RowInput { get; }

        /// <summary>Gets the row input cell of a two-input table or the only input cell, or null when it was deleted.</summary>
        internal string? Input1 { get; }

        /// <summary>Gets the column input cell of a two-input table, or null when it was deleted.</summary>
        internal string? Input2 { get; }
    }
}
