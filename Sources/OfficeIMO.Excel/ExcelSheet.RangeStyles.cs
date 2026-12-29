namespace OfficeIMO.Excel;

public partial class ExcelSheet {
    private static readonly Action<ExcelSheet, ExcelGridCell, RangeStyle> ApplyRangeStyleToCell =
        static (sheet, cell, style) => cell.StyleIndex = style.Resolve(sheet._excelDocument, cell.StyleIndex ?? 0U);

    // One set per sheet is reused by consecutive range edits; a nested or concurrent edit takes a new one.
    private RangeStyleSet? _rangeStyles;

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
        RangeStyleSet styles = Interlocked.Exchange(ref _rangeStyles, null) ?? new RangeStyleSet();
        RangeStyle style = styles.Get(operation, derive);
        try {
            if (_isBatchOperation || Locking.IsNoLock) {
                StyleCellsLocked(range, firstRow, firstColumn, lastRow, lastColumn, styles, style);
                return;
            }

            ReaderWriterLockSlim lck = _excelDocument.EnsureLock();
            if (lck.IsWriteLockHeld) {
                StyleCellsLocked(range, firstRow, firstColumn, lastRow, lastColumn, styles, style);
                return;
            }

            lck.EnterWriteLock();
            try {
                StyleCellsLocked(range, firstRow, firstColumn, lastRow, lastColumn, styles, style);
            } finally {
                lck.ExitWriteLock();
            }
        } finally {
            if (operation == null) style.Reset(null, null);
            _rangeStyles = styles;
        }
    }

    private void StyleCellsLocked(ExcelRange? range, int firstRow, int firstColumn, int lastRow, int lastColumn,
        RangeStyleSet styles, RangeStyle style) {
        // Cells in a pending buffer take their styles there.
        MaterializeDeferredDataSetImportKeepingPendingCells();
        // Materialize the workbook while the write lock is held, before another thread can record a cell edit against
        // the deferred package.
        styles.KeepWhileUnchanged(_excelDocument.GetAttachedStylesheet());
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
    /// The changes the last range edits made. Code that formats row by row repeats a few of them, and each then finds
    /// what it resolved before.
    /// </summary>
    private sealed class RangeStyleSet {
        private const int SlotCount = 64;
        private readonly RangeStyle?[] _slots = new RangeStyle?[SlotCount];
        private RangeStyle? _derived;
        private ExcelStylesheet? _stylesheet;
        private int _derivationVersion;

        /// <summary>
        /// Drops what every change resolved unless it came from this stylesheet and it still stands by it. All changes
        /// share one stylesheet, so replaced ones are not kept. Call it before the first cell of an edit.
        /// </summary>
        internal void KeepWhileUnchanged(ExcelStylesheet? stylesheet) {
            if (stylesheet != null && ReferenceEquals(stylesheet, _stylesheet) && stylesheet.DerivationVersion == _derivationVersion) return;
            foreach (RangeStyle? style in _slots) style?.ForgetResolved();
            _stylesheet = stylesheet;
            _derivationVersion = stylesheet?.DerivationVersion ?? 0;
        }

        internal RangeStyle Get(ExcelStyleOperation? operation, Func<ExcelStylesheet, uint, uint>? derive) {
            if (operation == null) {
                RangeStyle derived = _derived ??= new RangeStyle();
                derived.Reset(null, derive);
                return derived;
            }

            ref RangeStyle? slot = ref _slots[operation.GetHashCode() & (SlotCount - 1)];
            RangeStyle style = slot ??= new RangeStyle();
            if (!ReferenceEquals(style.Operation, operation)) style.Reset(operation, null);
            return style;
        }
    }

    /// <summary>
    /// The style change of a range edit and the styles it has resolved so far, keyed by the style a cell had. Cells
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
            ForgetResolved();
        }

        internal void ForgetResolved() {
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
