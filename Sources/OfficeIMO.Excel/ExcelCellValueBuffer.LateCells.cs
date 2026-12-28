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

        /// <summary>The index of the cell <see cref="Add"/> took last; late cells are counted after it.</summary>
        internal int LastAddedCell => OrderedCellCount - 1;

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
            for (int i = 0; i < added; i++) {
                _headers.Add(0);
                _payloads.Add(0L);
            }

            int row = _rows.Count - 1, lateRow = late._rows.Count - 1;
            for (int i = CountNewRows(late); i > 0; i--) _rows.Add(default);
            bool styled = HasCellStyles || late.HasCellStyles;

            // Cells move from the last one back, into room at or after their old place, until no late cell is left; the
            // cells before that stay where they are.
            int cell = ordered - 1, lateCell = added - 1, target = ordered + added - 1;
            for (int targetRow = _rows.Count - 1; lateRow >= 0; targetRow--) {
                int number = row >= 0 ? _rows[row].RowNumber : 0;
                int lateNumber = late._rows[lateRow].RowNumber;
                int first = number >= lateNumber ? _rows[row--].FirstCell : cell + 1;
                int lateFirst = lateNumber >= number ? late._rows[lateRow--].FirstCell : lateCell + 1;
                while (cell >= first || lateCell >= lateFirst) {
                    if (lateCell < lateFirst
                        || (cell >= first && (_headers[cell] & ColumnMask) > (late._headers[lateCell] & ColumnMask))) {
                        _headers[target] = _headers[cell];
                        _payloads[target] = _payloads[cell];
                        if (styled) StoreStyle(target, ReadStyle(_styleChunks, cell));
                        cell--;
                    } else {
                        int header = late._headers[lateCell];
                        _headers[target] = header;
                        _payloads[target] = HoldsReference((ExcelBufferedCellKind)(header >> KindShift))
                            ? late._payloads[lateCell] + firstReference
                            : late._payloads[lateCell];
                        if (styled) StoreStyle(target, ReadStyle(late._styleChunks, lateCell));
                        lateCell--;
                    }

                    target--;
                }

                _rows[targetRow] = new RowEntry(Math.Max(number, lateNumber), target + 1);
            }

            _mergedMirrored += _lateMirrored;
            _lateMirrored = 0;
            _late = null;
            late.Release();
            _mergedCells += ordered + added;
            HasCellStyles = styled;
            Version++;
        }

        private int CountNewRows(ExcelCellValueBuffer late) {
            int count = 0, row = 0;
            for (int lateRow = 0; lateRow < late._rows.Count; lateRow++) {
                int number = late._rows[lateRow].RowNumber;
                while (row < _rows.Count && _rows[row].RowNumber < number) row++;
                if (row == _rows.Count || _rows[row].RowNumber != number) count++;
            }

            return count;
        }

        private static uint ReadStyle(uint[]?[] chunks, int index) {
            int chunkIndex = index >> StyleChunkBits;
            return chunkIndex < chunks.Length && chunks[chunkIndex] is { } chunk ? chunk[index & StyleChunkMask] : 0U;
        }

        private void StoreStyle(int index, uint style) {
            int chunkIndex = index >> StyleChunkBits;
            if (chunkIndex >= _styleChunks.Length) Array.Resize(ref _styleChunks, Math.Max(chunkIndex + 1, _styleChunks.Length * 2));
            if (_styleChunks[chunkIndex] == null && style == 0U) return;
            (_styleChunks[chunkIndex] ??= RentStyleChunk())[index & StyleChunkMask] = style;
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
        internal IEnumerable<string> EnumerateFormulas() {
            for (ExcelCellValueBuffer? buffer = this; buffer != null; buffer = buffer._late) {
                for (int index = 0; index < buffer._headers.Count; index++) {
                    if (buffer.IsFormula(index)) yield return (string)buffer._references[(int)buffer._payloads[index]];
                }
            }
        }

        /// <summary>Replaces every formula with what <paramref name="rewrite"/> makes of it, for Excel to calculate on opening.</summary>
        internal void RewriteFormulas(Func<string, string> rewrite) {
            for (ExcelCellValueBuffer? buffer = this; buffer != null; buffer = buffer._late) {
                for (int index = 0; index < buffer._headers.Count; index++) {
                    if (!buffer.IsFormula(index)) continue;
                    int reference = (int)buffer._payloads[index];
                    buffer._references[reference] = rewrite((string)buffer._references[reference]);
                    buffer._payloads[index] = (1L << FlagShift) | (uint)reference;
                }
            }

            Version++;
        }

        // The block holds no formulas, so they are only among the other cells.
        private bool IsFormula(int index) => (ExcelBufferedCellKind)(_headers[index] >> KindShift) == ExcelBufferedCellKind.Formula;
    }
}
