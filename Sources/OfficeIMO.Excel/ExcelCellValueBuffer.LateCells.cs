namespace OfficeIMO.Excel {
    internal sealed partial class ExcelCellValueBuffer {
        private const int MergeRatioLimit = 16;
        private const int MinimumMergeLimit = 1 << 16;

        // Cells written after a later cell, such as a formula column added in a second pass or values in an inserted row.
        // They are kept in their own ascending buffer and merged once something needs every cell in order. Until then
        // their indexes follow the indexes of the cells in order.
        private ExcelCellValueBuffer? _late;
        private int _lateMirrored;
        private int _mergedMirrored;
        private long _mergedCells;

        /// <summary>The number of cells in order, without the late ones.</summary>
        private int OrderedCellCount => _headers.Count + _blockRows * _blockColumns;

        /// <summary>
        /// Gets how many of the first cells the worksheet holds as well: the ones written before the buffer was large
        /// enough to be saved directly, and later ones written between them.
        /// </summary>
        internal int MirroredCellCount {
            get {
                MergeLateCells();
                return ExcelSheet.PendingDirectCellValueMinimumCellCount - 1 + _mergedMirrored;
            }
        }

        /// <summary>Gets whether the worksheet holds the cell as well.</summary>
        internal bool IsMirrored(int cellIndex) {
            int lateIndex = _late == null ? -1 : cellIndex - OrderedCellCount;
            return lateIndex >= 0
                ? lateIndex < _lateMirrored
                : cellIndex < ExcelSheet.PendingDirectCellValueMinimumCellCount - 1 + _mergedMirrored;
        }

        /// <summary>
        /// Gets whether a cell that belongs before the last one, and is not in the buffer yet, may join it. Writes in
        /// ascending order cost no more than appended ones, but each write that goes back starts another merge; once
        /// the merges would cost more than moving the cells to the worksheet, no more are taken.
        /// </summary>
        internal bool CanAddLate(int row, int column) {
            if (row <= 0 || column <= 0 || column > ExcelA1.MaxColumns
                || OrderedCellCount < ExcelSheet.PendingDirectCellValueMinimumCellCount) {
                return false;
            }

            return _late == null || _late.CanAdd(row, column)
                || _mergedCells + CellCount <= Math.Max(MinimumMergeLimit, (long)CellCount * MergeRatioLimit);
        }

        /// <summary>Adds a cell <see cref="CanAddLate"/> admits and returns its index.</summary>
        internal int AddLate(int row, int column, in ExcelBufferedCell cell) {
            if (_late != null && !_late.CanAdd(row, column)) MergeLateCells();
            ExpandBlock();
            ExcelCellValueBuffer late = _late ??= new ExcelCellValueBuffer();
            if (late.CellCount == _lateMirrored && PrecedesMirroredEnd(row, column)) _lateMirrored++;
            late.Add(row, column, cell);
            Version++;
            if (column > _maximumColumn) _maximumColumn = column;
            if (column < _firstColumn) _firstColumn = column;
            NoteColumnShape(column, cell.Kind);
            return CellCount - 1;
        }

        private bool PrecedesMirroredEnd(int row, int column) {
            int last = ExcelSheet.PendingDirectCellValueMinimumCellCount - 2 + _mergedMirrored;
            int low = 0, high = _rows.Count - 1;
            while (low < high) {
                int middle = low + ((high - low + 1) >> 1);
                if (_rows[middle].FirstCell <= last) low = middle;
                else high = middle - 1;
            }

            int lastRow = _rows[low].RowNumber;
            return row < lastRow || (row == lastRow && column < (_headers[last] & ColumnMask));
        }

        /// <summary>Puts late cells in their places. It moves cell indexes, so it needs the workbook write lock.</summary>
        private void MergeLateCells() {
            if (_late is not { } late) return;

            int ordered = _headers.Count, added = late._headers.Count;
            int firstReference = _references.Count;
            for (int i = 0; i < late._references.Count; i++) _references.Add(late._references[i]);

            ChunkedList<long> payloads = _payloads;
            ChunkedList<int> headers = _headers;
            ChunkedList<RowEntry> rows = _rows;
            uint[]?[] styles = _styleChunks;
            bool styled = HasCellStyles || late.HasCellStyles;
            _payloads = new ChunkedList<long>();
            _headers = new ChunkedList<int>();
            _rows = new ChunkedList<RowEntry>();
            _styleChunks = new uint[]?[Math.Max(8, ((ordered + added) >> StyleChunkBits) + 1)];

            int row = 0, lateRow = 0;
            while (row < rows.Count || lateRow < late._rows.Count) {
                int number = row < rows.Count ? rows[row].RowNumber : int.MaxValue;
                int lateNumber = lateRow < late._rows.Count ? late._rows[lateRow].RowNumber : int.MaxValue;
                int index = 0, end = 0, lateIndex = 0, lateEnd = 0;
                if (number <= lateNumber) {
                    index = rows[row].FirstCell;
                    end = ++row < rows.Count ? rows[row].FirstCell : ordered;
                }
                if (lateNumber <= number) {
                    lateIndex = late._rows[lateRow].FirstCell;
                    lateEnd = ++lateRow < late._rows.Count ? late._rows[lateRow].FirstCell : added;
                }

                _rows.Add(new RowEntry(Math.Min(number, lateNumber), _headers.Count));
                while (index < end || lateIndex < lateEnd) {
                    if (lateIndex == lateEnd
                        || (index < end && (headers[index] & ColumnMask) < (late._headers[lateIndex] & ColumnMask))) {
                        _headers.Add(headers[index]);
                        _payloads.Add(payloads[index]);
                        if (styled) CopyStyle(styles, index);
                        index++;
                    } else {
                        int header = late._headers[lateIndex];
                        _headers.Add(header);
                        _payloads.Add(HoldsReference(header) ? late._payloads[lateIndex] + firstReference : late._payloads[lateIndex]);
                        if (styled) CopyStyle(late._styleChunks, lateIndex);
                        lateIndex++;
                    }
                }
            }

            _mergedMirrored += _lateMirrored;
            _lateMirrored = 0;
            _late = null;
            _mergedCells += ordered + added;
            HasCellStyles = styled;
            Version++;
        }

        private static bool HoldsReference(int header) =>
            (ExcelBufferedCellKind)(header >> KindShift) is ExcelBufferedCellKind.Text or ExcelBufferedCellKind.Value;

        private void CopyStyle(uint[]?[] chunks, int from) {
            int chunkIndex = from >> StyleChunkBits;
            uint style = chunkIndex < chunks.Length && chunks[chunkIndex] is { } chunk ? chunk[from & StyleChunkMask] : 0U;
            if (style == 0U) return;
            int to = _headers.Count - 1;
            (_styleChunks[to >> StyleChunkBits] ??= new uint[1 << StyleChunkBits])[to & StyleChunkMask] = style;
        }

        /// <summary>Moves the rows from <paramref name="firstRow"/> on down by <paramref name="count"/>.</summary>
        internal void ShiftRows(int firstRow, int count) {
            _late?.ShiftRows(firstRow, count);
            if (RowCount < firstRow) return;
            ExpandBlock();
            Version++;
            for (int index = _rows.Count - 1; index >= 0 && _rows[index].RowNumber >= firstRow; index--) {
                _rows[index] = new RowEntry(_rows[index].RowNumber + count, _rows[index].FirstCell);
            }

            RowCount += count;
        }

        /// <summary>Gets the formulas, in no particular order.</summary>
        internal IEnumerable<DirectFormulaCellValue> EnumerateFormulas() {
            for (ExcelCellValueBuffer? buffer = this; buffer != null; buffer = buffer._late) {
                for (int index = 0; index < buffer._headers.Count; index++) {
                    if (buffer.TryGetFormula(index, out DirectFormulaCellValue formula)) yield return formula;
                }
            }
        }

        /// <summary>Replaces every formula with what <paramref name="rewrite"/> makes of it.</summary>
        internal void RewriteFormulas(Func<DirectFormulaCellValue, DirectFormulaCellValue> rewrite) {
            for (ExcelCellValueBuffer? buffer = this; buffer != null; buffer = buffer._late) {
                for (int index = 0; index < buffer._headers.Count; index++) {
                    if (buffer.TryGetFormula(index, out DirectFormulaCellValue formula)) {
                        buffer._references[(int)buffer._payloads[index]] = rewrite(formula);
                    }
                }
            }

            Version++;
        }

        // The block holds no arbitrary objects, so formulas are only among the other cells.
        private bool TryGetFormula(int index, out DirectFormulaCellValue formula) {
            if ((ExcelBufferedCellKind)(_headers[index] >> KindShift) == ExcelBufferedCellKind.Value
                && _references[(int)_payloads[index]] is DirectFormulaCellValue found) {
                formula = found;
                return true;
            }

            formula = default;
            return false;
        }
    }
}
