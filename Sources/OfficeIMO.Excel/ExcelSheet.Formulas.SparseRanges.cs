using System.Collections;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        /// <summary>The most cells of one formula's ranges, or elements of its arrays, held in memory at a time.</summary>
        private const int MaxResolvedFormulaRangeCells = 4 * 1024 * 1024;
        /// <summary>The most cells an array result may fill, and the budget of work repeated for every element.</summary>
        private const int MaxFormulaArrayCells = 100000;
        /// <summary>The most cells an aggregate visits one at a time.</summary>
        private const long MaxVisitedFormulaRangeCells = 64L * 1024 * 1024;
        // Finding a sheet's used rows costs more than reading a range of this size.
        private const int SmallFormulaRangeCells = 4096;

        /// <summary>
        /// Row-major values whose last stored row stands for every row after it, as the blank rows below the used part
        /// of a whole-column reference do. Reading it as a list still gives every position of the range.
        /// </summary>
        private sealed class FormulaSparseRange : IReadOnlyList<FormulaArgumentValue> {
            internal FormulaSparseRange(IReadOnlyList<FormulaArgumentValue> stored, int rows, int columns) {
                Stored = stored;
                Rows = rows;
                Columns = columns;
            }

            internal IReadOnlyList<FormulaArgumentValue> Stored { get; }
            internal int Rows { get; }
            internal int Columns { get; }
            internal int StoredRows => Stored.Count / Columns;
            public int Count => Rows * Columns;

            public FormulaArgumentValue this[int index] => index < Stored.Count
                ? Stored[index] : Stored[Stored.Count - Columns + index % Columns];

            public IEnumerator<FormulaArgumentValue> GetEnumerator() {
                for (int index = 0; index < Count; index++) yield return this[index];
            }

            IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();
        }

        /// <summary>
        /// The positions to visit in ranges of one shape: each is visited once, except that the last stored row counts
        /// for all the equal rows after it.
        /// </summary>
        private struct FormulaRangeWalk {
            private readonly int _count;
            private int _columns;
            private int _storedRows;
            private bool _complete;

            internal FormulaRangeWalk(int count) {
                _count = count;
                _columns = _storedRows = 0;
                _complete = false;
            }

            internal void Include(IReadOnlyList<FormulaArgumentValue> values) {
                if (values is not FormulaSparseRange sparse || _columns != 0 && _columns != sparse.Columns) {
                    _complete = true;
                    return;
                }
                _columns = sparse.Columns;
                _storedRows = Math.Max(_storedRows, sparse.StoredRows);
            }

            internal int Count => _complete || _columns == 0 ? _count : _storedRows * _columns;
            internal int Weight(int index) =>
                _complete || _columns == 0 || index < (_storedRows - 1) * _columns ? 1 : _count / _columns - _storedRows + 1;
        }

        private static FormulaRangeWalk WalkRange(IReadOnlyList<FormulaArgumentValue> values) {
            var walk = new FormulaRangeWalk(values.Count);
            walk.Include(values);
            return walk;
        }

        /// <summary>The distinct stored values of a range: enough to find an unresolved or populated cell.</summary>
        private static IReadOnlyList<FormulaArgumentValue> GetStoredValues(IReadOnlyList<FormulaArgumentValue> values) =>
            values is FormulaSparseRange sparse ? sparse.Stored : values;

        /// <summary>The values an aggregate folds, which skip the blank rows after the last stored one.</summary>
        private static IReadOnlyList<FormulaArgumentValue> GetAggregateValues(IReadOnlyList<FormulaArgumentValue> values) {
            if (values is not FormulaSparseRange sparse) return values;
            for (int index = sparse.Stored.Count - sparse.Columns; index < sparse.Stored.Count; index++)
                if (sparse.Stored[index].HasValue) return values;
            return sparse.Stored;
        }

        private static IReadOnlyList<FormulaArgumentValue> CreateRangeValues(FormulaArgumentValue[] stored, int rows, int columns) =>
            stored.Length == (long)rows * columns ? stored : new FormulaSparseRange(stored, rows, columns);

        private static FormulaArrayValue CreateRangeArray(IReadOnlyList<FormulaArgumentValue> values, int rows, int columns) =>
            new FormulaArrayValue(rows, columns, (FormulaArgumentValue[])GetStoredValues(values), isScalarArgument: values.Count == 1);

        /// <summary>
        /// The last row of a range that has to be read. When it is above <paramref name="r2"/>, it is the first row
        /// without stored cells, and every row below it is blank too.
        /// </summary>
        private int GetStoredRangeBottom(ExcelSheet sheet, int r1, int c1, int r2, int c2) {
            if (((long)r2 - r1 + 1) * ((long)c2 - c1 + 1) <= SmallFormulaRangeCells) return r2;
            while (true) {
                int blank = Math.Max(sheet.GetUsedFormulaExtent().Rows, r1 - 1) + 1;
                if (blank >= r2) return r2;
                if (!sheet.HasDynamicFormulaArrays) return blank;
                // A spill that is not calculated yet can add rows. Reading a blank cell it can reach calculates it.
                IReadOnlyList<FixedArrayOwner> owners = sheet.GetFixedArraySheetIndex().DynamicOwners;
                for (int index = 0; index < owners.Count; index++) {
                    int column = Math.Max(c1, owners[index].Left);
                    if (column <= c2 && !sheet.TryGetDynamicArrayPlan(owners[index].Cell, out _)
                        && CanDynamicOwnerReachCell(owners[index], blank, column)) ResolveFormulaDependency(sheet, blank, column);
                }
                if (Math.Max(sheet.GetUsedFormulaExtent().Rows, r1 - 1) + 1 == blank) return blank;
            }
        }

        private bool HasDynamicFormulaArrays =>
            _formulaEvaluationCache != null && GetFixedArraySheetIndex().DynamicOwners.Count != 0;

        /// <summary>The last row and column holding a value, a formula or array output; a pass measures them once.</summary>
        private (int Rows, int Columns) GetUsedFormulaExtent() {
            if (_formulaEvaluationCache == null) return MeasureUsedFormulaExtent();
            FixedArraySheetIndex index = GetFixedArraySheetIndex();
            if (!index.IsExtentMeasured) {
                (int rows, int columns) = MeasureUsedFormulaExtent();
                index.IncludeInExtent(rows, columns);
                foreach (FixedArrayOwner owner in index.Owners) index.IncludeInExtent(owner.Bottom, owner.Right);
                index.IsExtentMeasured = true;
            }
            return (index.UsedRows, index.UsedColumns);
        }

        private (int Rows, int Columns) MeasureUsedFormulaExtent() {
            int rows = 0, columns = 0;
            foreach (ExcelFormulaCell cell in EnumerateStoredFormulaCells()) {
                if (!cell.HasFormula && !cell.HasContent || !cell.Record!.TryGetPosition(out int row, out int column)) continue;
                if (row > rows) rows = row;
                if (column > columns) columns = column;
            }
            return (rows, columns);
        }
    }
}
