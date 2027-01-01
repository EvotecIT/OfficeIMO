namespace OfficeIMO.Excel {
    /// <summary>
    /// The rows of a worksheet that hold something, in runs. Cells that only carry a style belong to no run, and a longer
    /// stretch of blank rows separates two runs, so a value far down a sheet does not surround itself with blank rows.
    /// </summary>
    internal sealed class ExcelContentRows {
        /// <summary>Blank rows between two rows of one run. The OpenDocument reader keeps as many.</summary>
        internal const int MaxBlankRows = 100;

        private readonly List<Run> _runs = new List<Run>();
        private bool _ordered = true;
        private int _previousStoredRow;

        internal readonly struct Run {
            internal Run(int firstRow, int lastRow) { FirstRow = firstRow; LastRow = lastRow; }
            internal int FirstRow { get; }
            internal int LastRow { get; }
            internal int Count => LastRow - FirstRow + 1;
        }

        /// <summary>Whether the sheet stores its rows from top to bottom, blank ones included, and each row once.</summary>
        internal bool StoredInOrder { get; private set; } = true;

        internal bool IsEmpty => _runs.Count == 0;
        internal int FirstColumn { get; private set; } = int.MaxValue;
        internal int LastColumn { get; private set; }
        private System.Collections.BitArray? _columns;

        /// <summary>Takes note of a column that holds something. <see cref="Add"/> does so for a single cell.</summary>
        internal void NoteColumn(int column) {
            if (column <= 0 || column > ExcelA1.MaxColumns) return;
            (_columns ??= new System.Collections.BitArray(ExcelA1.MaxColumns + 1))[column] = true;
        }

        /// <summary>The columns of a range without the blank stretches of more than <see cref="MaxBlankRows"/>, or null when
        /// it has none. The first column always stays.</summary>
        internal int[]? SelectColumns(int firstColumn, int lastColumn) {
            if (_columns == null || lastColumn - firstColumn <= MaxBlankRows) return null;
            var kept = new List<int> { firstColumn };
            for (int column = firstColumn + 1; column <= lastColumn; column++) {
                if (!_columns[column]) continue;
                int previous = kept[kept.Count - 1];
                if (column - previous - 1 <= MaxBlankRows) {
                    for (int blank = previous + 1; blank < column; blank++) kept.Add(blank);
                }
                kept.Add(column);
            }
            return kept.Count == lastColumn - firstColumn + 1 ? null : kept.ToArray();
        }

        /// <summary>The runs from top to bottom.</summary>
        internal IReadOnlyList<Run> Runs {
            get {
                if (!_ordered) {
                    var runs = _runs.OrderBy(static run => run.FirstRow).ToList();
                    _runs.Clear();
                    _ordered = true;
                    foreach (Run run in runs) AddRun(run.FirstRow, run.LastRow);
                }
                return _runs;
            }
        }

        /// <summary>Takes note of the next stored row, whether it holds something or not.</summary>
        internal void NoteStoredRow(int firstRow, int lastRow) {
            if (firstRow <= _previousStoredRow || lastRow > firstRow) StoredInOrder = false;
            _previousStoredRow = Math.Max(_previousStoredRow, lastRow);
        }

        internal void Add(int firstRow, int lastRow, int firstColumn, int lastColumn) {
            if (firstRow <= 0 || firstColumn <= 0 || lastRow > ExcelA1.MaxRows || lastColumn > ExcelA1.MaxColumns) return;
            if (firstColumn < FirstColumn) FirstColumn = firstColumn;
            if (lastColumn > LastColumn) LastColumn = lastColumn;
            if (firstColumn == lastColumn) NoteColumn(firstColumn);
            AddRun(firstRow, lastRow);
        }

        private void AddRun(int firstRow, int lastRow) {
            if (_runs.Count > 0) {
                Run last = _runs[_runs.Count - 1];
                if (firstRow >= last.FirstRow && firstRow - last.LastRow - 1 <= MaxBlankRows) {
                    if (lastRow > last.LastRow) _runs[_runs.Count - 1] = new Run(last.FirstRow, lastRow);
                    return;
                }
                if (firstRow < last.FirstRow) _ordered = false;
            }
            _runs.Add(new Run(firstRow, lastRow));
        }
    }
}
