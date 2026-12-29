namespace OfficeIMO.Excel;

public partial class ExcelSheet {
    private static readonly Action<ExcelSheet, ExcelGridCell, RangeStyle> ApplyRangeStyleToCell =
        static (sheet, cell, style) => cell.StyleIndex = style.Resolve(sheet._excelDocument, cell.StyleIndex ?? 0U);

    // One resolver per sheet is reused by consecutive range edits; a nested or concurrent edit takes a new one.
    private RangeStyle? _rangeStyle;

    /// <summary>
    /// Applies one style change to every cell of a range under one write lock. The change is resolved once for each
    /// distinct style the cells already have, and each cell then takes the resolved style index.
    /// </summary>
    internal void StyleCells(ExcelRange range, ExcelStyleOperation operation) =>
        StyleCells(range, 0, 0, 0, 0, operation, null);

    /// <inheritdoc cref="StyleCells(ExcelRange, ExcelStyleOperation)"/>
    internal void StyleCells(int firstRow, int firstColumn, int lastRow, int lastColumn, ExcelStyleOperation operation) =>
        StyleCells(null, firstRow, firstColumn, lastRow, lastColumn, operation, null);

    /// <summary>
    /// Applies a stylesheet derivation that has no recorded operation to every cell of a range, deriving once for each
    /// distinct style the cells already have.
    /// </summary>
    internal void StyleCells(ExcelRange range, Func<ExcelStylesheet, uint, uint> derive) =>
        StyleCells(range, 0, 0, 0, 0, null, derive);

    private void StyleCells(ExcelRange? range, int firstRow, int firstColumn, int lastRow, int lastColumn,
        ExcelStyleOperation? operation, Func<ExcelStylesheet, uint, uint>? derive) {
        RangeStyle style = Interlocked.Exchange(ref _rangeStyle, null) ?? new RangeStyle();
        style.Reset(operation, derive);
        try {
            if (_isBatchOperation || Locking.IsNoLock) {
                StyleCellsLocked(range, firstRow, firstColumn, lastRow, lastColumn, style);
                return;
            }

            ReaderWriterLockSlim lck = _excelDocument.EnsureLock();
            if (lck.IsWriteLockHeld) {
                StyleCellsLocked(range, firstRow, firstColumn, lastRow, lastColumn, style);
                return;
            }

            lck.EnterWriteLock();
            try {
                StyleCellsLocked(range, firstRow, firstColumn, lastRow, lastColumn, style);
            } finally {
                lck.ExitWriteLock();
            }
        } finally {
            style.Reset(null, null);
            _rangeStyle = style;
        }
    }

    private void StyleCellsLocked(ExcelRange? range, int firstRow, int firstColumn, int lastRow, int lastColumn, RangeStyle style) {
        // Cells in a pending buffer take their styles there.
        MaterializeDeferredDataSetImportKeepingPendingCells();
        // Materialize the workbook while the write lock is held, before another thread can record a cell edit against
        // the deferred package.
        _ = OfficeIMO.Excel.OpenXml.ExcelPartRef.Workbook(_excelDocument);
        if (range == null) {
            StyleArea(firstRow, firstColumn, lastRow, lastColumn, style);
        } else {
            for (int index = 0; index < range.AreaCount; index++) {
                var area = range.Area(index);
                StyleArea(area.r1, area.c1, area.r2, area.c2, style);
            }
        }

        MarkRequiresSavePreparation();
    }

    private void StyleArea(int firstRow, int firstColumn, int lastRow, int lastColumn, RangeStyle style) {
        ExcelStyleOperation? operation = style.Operation;
        for (int row = firstRow; row <= lastRow; row++) {
            for (int column = StyleBufferedCells(row, firstColumn, lastColumn, style); column <= lastColumn; column++) {
                if (operation != null && TryDeferCellStyle(row, column, operation)) continue;
                WriteCellStyle(row, column, ApplyRangeStyleToCell, style);
            }
        }
    }

    /// <summary>
    /// Styles the buffered cells that start the range's part of a row, finding their place once, and returns the first
    /// column left for <see cref="WriteCellStyle(int, int, ExcelStyleOperation)"/>.
    /// </summary>
#if NETCOREAPP3_0_OR_GREATER
    [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.AggressiveOptimization)]
#endif
    private int StyleBufferedCells(int row, int firstColumn, int lastColumn, RangeStyle style) {
        if (_pendingCellValueDirectSaveBuffer is not { } buffer || !CanAcceptPendingDirectCell()) return firstColumn;
        int first = buffer.FindAdjacentCells(row, firstColumn, lastColumn, out int count);
        // The worksheet holds the first cells of the buffer as well, and they take their style there.
        if (count == 0 || buffer.IsMirrored(first)) return firstColumn;
        for (int cell = first; cell < first + count; cell++) {
            buffer.SetStyle(cell, style.Resolve(_excelDocument, GetEffectiveBufferedStyle(buffer, cell)));
        }

        return firstColumn + count;
    }

    /// <summary>
    /// The style change of one range edit and the styles it has resolved so far, keyed by the style a cell had. Cells
    /// usually share one or two styles, as when a row holds a date, so two pairs are kept inline and the rest in a map
    /// made on demand.
    /// </summary>
    private sealed class RangeStyle {
        private Func<ExcelStylesheet, uint, uint>? _derive;
        private bool _hasFirst;
        private uint _firstBase;
        private uint _firstStyle;
        private bool _hasSecond;
        private uint _secondBase;
        private uint _secondStyle;
        private Dictionary<uint, uint>? _others;

        internal ExcelStyleOperation? Operation { get; private set; }

        internal void Reset(ExcelStyleOperation? operation, Func<ExcelStylesheet, uint, uint>? derive) {
            Operation = operation;
            _derive = derive;
            _hasFirst = false;
            _hasSecond = false;
            _others?.Clear();
        }

        internal uint Resolve(ExcelDocument document, uint baseStyle) {
            if (_hasFirst && _firstBase == baseStyle) return _firstStyle;
            if (_hasSecond && _secondBase == baseStyle) return _secondStyle;
            if (_others != null && _others.TryGetValue(baseStyle, out uint known)) return known;

            uint style = Operation != null
                ? document.ApplyCellStyle(baseStyle, Operation)
                : Derive(document, _derive!, baseStyle);
            if (!_hasFirst) {
                _hasFirst = true;
                _firstBase = baseStyle;
                _firstStyle = style;
            } else if (!_hasSecond) {
                _hasSecond = true;
                _secondBase = baseStyle;
                _secondStyle = style;
            } else {
                (_others ??= new Dictionary<uint, uint>()).Add(baseStyle, style);
            }

            return style;
        }

        private static uint Derive(ExcelDocument document, Func<ExcelStylesheet, uint, uint> derive, uint baseStyle) =>
            document.EditCellStyles(styles => derive(styles, baseStyle));
    }
}
