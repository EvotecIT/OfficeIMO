namespace OfficeIMO.Excel {
    public partial class ExcelSheet {

        // The cell setters run once per cell, so they are compiled optimized from the first call rather than tiered up.
        /// <inheritdoc cref="CellValue(int,int,object)" />
#if NETCOREAPP3_0_OR_GREATER
        [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.AggressiveOptimization)]
#endif
        internal void CellValue(int row, int column, string value) {
            if (value == null) {
                CellValue(row, column, (object?)null);
                return;
            }
            if (TryDeferCellValue(row, column, value)) return;
            using var formulaMarks = DeferDefinedNameFormulaMarksForValueWrite();
            if (TrySetPendingDirectCell(row, column, ExcelBufferedCell.Text(value))) {
                return;
            }

            using var preserveFastSaveState = _excelDocument.PreserveDirectDataSetFastSaveStateForExternalCellMutation(this, row, column);
            if (HasCellValueWriteAccess) {
                MaterializeDeferredDataSetImportIfNeeded();
                CellStringValueCore(row, column, value);
                return;
            }

            MaterializeDeferredDataSetImportIfNeeded();
            var lck = _excelDocument.EnsureLock();
            lck.EnterWriteLock();
            try {
                CellStringValueCore(row, column, value);
            } finally {
                lck.ExitWriteLock();
            }
        }

        /// <inheritdoc cref="CellValue(int,int,object)" />
#if NETCOREAPP3_0_OR_GREATER
        [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.AggressiveOptimization)]
#endif
        internal void CellValue(int row, int column, double value) {
            if (TryDeferCellValue(row, column, value)) return;
            using var formulaMarks = DeferDefinedNameFormulaMarksForValueWrite();
            if (TrySetPendingDirectCell(row, column, ExcelBufferedCell.Number(value))) {
                return;
            }

            using var preserveFastSaveState = _excelDocument.PreserveDirectDataSetFastSaveStateForExternalCellMutation(this, row, column);
            if (HasCellValueWriteAccess) {
                MaterializeDeferredDataSetImportIfNeeded();
                CellDoubleValueCore(row, column, value);
                return;
            }

            MaterializeDeferredDataSetImportIfNeeded();
            var lck = _excelDocument.EnsureLock();
            lck.EnterWriteLock();
            try {
                CellDoubleValueCore(row, column, value);
            } finally {
                lck.ExitWriteLock();
            }
        }

        /// <inheritdoc cref="CellValue(int,int,object)" />
        internal void CellValue(int row, int column, float value) {
            using var formulaMarks = DeferDefinedNameFormulaMarksForValueWrite();
            if (TrySetPendingDirectCellValue(row, column, value)) {
                return;
            }

            using var preserveFastSaveState = _excelDocument.PreserveDirectDataSetFastSaveStateForExternalCellMutation(this, row, column);
            if (HasCellValueWriteAccess) {
                MaterializeDeferredDataSetImportIfNeeded();
                CellDoubleValueCore(row, column, (double)value);
                return;
            }

            MaterializeDeferredDataSetImportIfNeeded();
            var lck = _excelDocument.EnsureLock();
            lck.EnterWriteLock();
            try {
                CellDoubleValueCore(row, column, (double)value);
            } finally {
                lck.ExitWriteLock();
            }
        }

        /// <inheritdoc cref="CellValue(int,int,object)" />
#if NETCOREAPP3_0_OR_GREATER
        [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.AggressiveOptimization)]
#endif
        internal void CellValue(int row, int column, decimal value) {
            if (TryDeferCellValue(row, column, value)) return;
            using var formulaMarks = DeferDefinedNameFormulaMarksForValueWrite();
            if (TrySetPendingDirectCellValue(row, column, value)) {
                return;
            }

            using var preserveFastSaveState = _excelDocument.PreserveDirectDataSetFastSaveStateForExternalCellMutation(this, row, column);
            if (HasCellValueWriteAccess) {
                MaterializeDeferredDataSetImportIfNeeded();
                CellDecimalValueCore(row, column, value);
                return;
            }

            MaterializeDeferredDataSetImportIfNeeded();
            var lck = _excelDocument.EnsureLock();
            lck.EnterWriteLock();
            try {
                CellDecimalValueCore(row, column, value);
            } finally {
                lck.ExitWriteLock();
            }
        }

        /// <inheritdoc cref="CellValue(int,int,object)" />
#if NETCOREAPP3_0_OR_GREATER
        [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.AggressiveOptimization)]
#endif
        internal void CellValue(int row, int column, int value) {
            if (TryDeferCellValue(row, column, value)) return;
            using var formulaMarks = DeferDefinedNameFormulaMarksForValueWrite();
            if (TrySetPendingDirectCell(row, column, ExcelBufferedCell.Int32(value))) {
                return;
            }

            using var preserveFastSaveState = _excelDocument.PreserveDirectDataSetFastSaveStateForExternalCellMutation(this, row, column);
            if (HasCellValueWriteAccess) {
                MaterializeDeferredDataSetImportIfNeeded();
                CellNumberTextValueCore(row, column, InvariantNumberText.Get(value));
                return;
            }

            MaterializeDeferredDataSetImportIfNeeded();
            var lck = _excelDocument.EnsureLock();
            lck.EnterWriteLock();
            try {
                CellNumberTextValueCore(row, column, InvariantNumberText.Get(value));
            } finally {
                lck.ExitWriteLock();
            }
        }

        /// <inheritdoc cref="CellValue(int,int,object)" />
#if NETCOREAPP3_0_OR_GREATER
        [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.AggressiveOptimization)]
#endif
        internal void CellValue(int row, int column, long value) {
            if (TryDeferCellValue(row, column, value)) return;
            using var formulaMarks = DeferDefinedNameFormulaMarksForValueWrite();
            if (TrySetPendingDirectCell(row, column, ExcelBufferedCell.Int64(value))) {
                return;
            }

            using var preserveFastSaveState = _excelDocument.PreserveDirectDataSetFastSaveStateForExternalCellMutation(this, row, column);
            if (HasCellValueWriteAccess) {
                MaterializeDeferredDataSetImportIfNeeded();
                CellIntegerValueCore(row, column, InvariantNumberText.Get(value), ExcelExactNumber.FitsNumberCell(value));
                return;
            }

            MaterializeDeferredDataSetImportIfNeeded();
            var lck = _excelDocument.EnsureLock();
            lck.EnterWriteLock();
            try {
                CellIntegerValueCore(row, column, InvariantNumberText.Get(value), ExcelExactNumber.FitsNumberCell(value));
            } finally {
                lck.ExitWriteLock();
            }
        }

        /// <inheritdoc cref="CellValue(int,int,object)" />
        internal void CellValue(int row, int column, short value) {
            using var formulaMarks = DeferDefinedNameFormulaMarksForValueWrite();
            if (TrySetPendingDirectCellValue(row, column, value)) {
                return;
            }

            using var preserveFastSaveState = _excelDocument.PreserveDirectDataSetFastSaveStateForExternalCellMutation(this, row, column);
            if (HasCellValueWriteAccess) {
                MaterializeDeferredDataSetImportIfNeeded();
                CellNumberTextValueCore(row, column, InvariantNumberText.Get(value));
                return;
            }

            MaterializeDeferredDataSetImportIfNeeded();
            var lck = _excelDocument.EnsureLock();
            lck.EnterWriteLock();
            try {
                CellNumberTextValueCore(row, column, InvariantNumberText.Get(value));
            } finally {
                lck.ExitWriteLock();
            }
        }

        /// <inheritdoc cref="CellValue(int,int,object)" />
#if NETCOREAPP3_0_OR_GREATER
        [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.AggressiveOptimization)]
#endif
        internal void CellValue(int row, int column, DateTime value) {
            if (TryDeferCellValue(row, column, value)) return;
            using var formulaMarks = DeferDefinedNameFormulaMarksForValueWrite();
            if (TrySetPendingDirectCell(row, column, ExcelBufferedCell.DateTimeCell(value))) {
                return;
            }

            using var preserveFastSaveState = _excelDocument.PreserveDirectDataSetFastSaveStateForExternalCellMutation(this, row, column);
            if (HasCellValueWriteAccess) {
                MaterializeDeferredDataSetImportIfNeeded();
                CellDateTimeValueCore(row, column, value);
                return;
            }

            MaterializeDeferredDataSetImportIfNeeded();
            var lck = _excelDocument.EnsureLock();
            lck.EnterWriteLock();
            try {
                CellDateTimeValueCore(row, column, value);
            } finally {
                lck.ExitWriteLock();
            }
        }

        /// <inheritdoc cref="CellValue(int,int,object)" />
        internal void CellValue(int row, int column, DateTimeOffset value) {
            using var formulaMarks = DeferDefinedNameFormulaMarksForValueWrite();
            if (TrySetPendingDirectCellValue(row, column, value)) {
                return;
            }

            using var preserveFastSaveState = _excelDocument.PreserveDirectDataSetFastSaveStateForExternalCellMutation(this, row, column);
            if (HasCellValueWriteAccess) {
                MaterializeDeferredDataSetImportIfNeeded();
                CellDateTimeOffsetValueCore(row, column, value);
                return;
            }

            MaterializeDeferredDataSetImportIfNeeded();
            var lck = _excelDocument.EnsureLock();
            lck.EnterWriteLock();
            try {
                CellDateTimeOffsetValueCore(row, column, value);
            } finally {
                lck.ExitWriteLock();
            }
        }

        /// <inheritdoc cref="CellValue(int,int,object)" />
#if NET6_0_OR_GREATER
        internal void CellValue(int row, int column, DateOnly value) {
            using var formulaMarks = DeferDefinedNameFormulaMarksForValueWrite();
            if (TrySetPendingDirectCellValue(row, column, value)) {
                return;
            }

            using var preserveFastSaveState = _excelDocument.PreserveDirectDataSetFastSaveStateForExternalCellMutation(this, row, column);
            if (HasCellValueWriteAccess) {
                MaterializeDeferredDataSetImportIfNeeded();
                CellDateOnlyValueCore(row, column, value);
                return;
            }

            MaterializeDeferredDataSetImportIfNeeded();
            var lck = _excelDocument.EnsureLock();
            lck.EnterWriteLock();
            try {
                CellDateOnlyValueCore(row, column, value);
            } finally {
                lck.ExitWriteLock();
            }
        }

        /// <inheritdoc cref="CellValue(int,int,object)" />
        internal void CellValue(int row, int column, TimeOnly value) {
            using var formulaMarks = DeferDefinedNameFormulaMarksForValueWrite();
            if (TrySetPendingDirectCellValue(row, column, value)) {
                return;
            }

            using var preserveFastSaveState = _excelDocument.PreserveDirectDataSetFastSaveStateForExternalCellMutation(this, row, column);
            if (HasCellValueWriteAccess) {
                MaterializeDeferredDataSetImportIfNeeded();
                CellTimeOnlyValueCore(row, column, value);
                return;
            }

            MaterializeDeferredDataSetImportIfNeeded();
            var lck = _excelDocument.EnsureLock();
            lck.EnterWriteLock();
            try {
                CellTimeOnlyValueCore(row, column, value);
            } finally {
                lck.ExitWriteLock();
            }
        }

        /// <inheritdoc cref="CellValue(int,int,object)" />
#endif
        internal void CellValue(int row, int column, TimeSpan value) {
            using var formulaMarks = DeferDefinedNameFormulaMarksForValueWrite();
            if (TrySetPendingDirectCellValue(row, column, value)) {
                return;
            }

            using var preserveFastSaveState = _excelDocument.PreserveDirectDataSetFastSaveStateForExternalCellMutation(this, row, column);
            if (HasCellValueWriteAccess) {
                MaterializeDeferredDataSetImportIfNeeded();
                CellTimeSpanValueCore(row, column, value);
                return;
            }

            MaterializeDeferredDataSetImportIfNeeded();
            var lck = _excelDocument.EnsureLock();
            lck.EnterWriteLock();
            try {
                CellTimeSpanValueCore(row, column, value);
            } finally {
                lck.ExitWriteLock();
            }
        }

        /// <inheritdoc cref="CellValue(int,int,object)" />
        internal void CellValue(int row, int column, uint value) {
            using var formulaMarks = DeferDefinedNameFormulaMarksForValueWrite();
            if (TrySetPendingDirectCellValue(row, column, value)) {
                return;
            }

            using var preserveFastSaveState = _excelDocument.PreserveDirectDataSetFastSaveStateForExternalCellMutation(this, row, column);
            if (HasCellValueWriteAccess) {
                MaterializeDeferredDataSetImportIfNeeded();
                CellNumberTextValueCore(row, column, InvariantNumberText.Get(value));
                return;
            }

            MaterializeDeferredDataSetImportIfNeeded();
            var lck = _excelDocument.EnsureLock();
            lck.EnterWriteLock();
            try {
                CellNumberTextValueCore(row, column, InvariantNumberText.Get(value));
            } finally {
                lck.ExitWriteLock();
            }
        }

        /// <inheritdoc cref="CellValue(int,int,object)" />
        internal void CellValue(int row, int column, ulong value) {
            using var formulaMarks = DeferDefinedNameFormulaMarksForValueWrite();
            if (TrySetPendingDirectCellValue(row, column, value)) {
                return;
            }

            using var preserveFastSaveState = _excelDocument.PreserveDirectDataSetFastSaveStateForExternalCellMutation(this, row, column);
            if (HasCellValueWriteAccess) {
                MaterializeDeferredDataSetImportIfNeeded();
                CellIntegerValueCore(row, column, InvariantNumberText.Get(value), ExcelExactNumber.FitsNumberCell(value));
                return;
            }

            MaterializeDeferredDataSetImportIfNeeded();
            var lck = _excelDocument.EnsureLock();
            lck.EnterWriteLock();
            try {
                CellIntegerValueCore(row, column, InvariantNumberText.Get(value), ExcelExactNumber.FitsNumberCell(value));
            } finally {
                lck.ExitWriteLock();
            }
        }

        /// <inheritdoc cref="CellValue(int,int,object)" />
        internal void CellValue(int row, int column, ushort value) {
            using var formulaMarks = DeferDefinedNameFormulaMarksForValueWrite();
            if (TrySetPendingDirectCellValue(row, column, value)) {
                return;
            }

            using var preserveFastSaveState = _excelDocument.PreserveDirectDataSetFastSaveStateForExternalCellMutation(this, row, column);
            if (HasCellValueWriteAccess) {
                MaterializeDeferredDataSetImportIfNeeded();
                CellNumberTextValueCore(row, column, InvariantNumberText.Get(value));
                return;
            }

            MaterializeDeferredDataSetImportIfNeeded();
            var lck = _excelDocument.EnsureLock();
            lck.EnterWriteLock();
            try {
                CellNumberTextValueCore(row, column, InvariantNumberText.Get(value));
            } finally {
                lck.ExitWriteLock();
            }
        }

        /// <inheritdoc cref="CellValue(int,int,object)" />
        internal void CellValue(int row, int column, byte value) {
            using var formulaMarks = DeferDefinedNameFormulaMarksForValueWrite();
            if (TrySetPendingDirectCellValue(row, column, value)) {
                return;
            }

            using var preserveFastSaveState = _excelDocument.PreserveDirectDataSetFastSaveStateForExternalCellMutation(this, row, column);
            if (HasCellValueWriteAccess) {
                MaterializeDeferredDataSetImportIfNeeded();
                CellNumberTextValueCore(row, column, InvariantNumberText.Get(value));
                return;
            }

            MaterializeDeferredDataSetImportIfNeeded();
            var lck = _excelDocument.EnsureLock();
            lck.EnterWriteLock();
            try {
                CellNumberTextValueCore(row, column, InvariantNumberText.Get(value));
            } finally {
                lck.ExitWriteLock();
            }
        }

        /// <inheritdoc cref="CellValue(int,int,object)" />
        internal void CellValue(int row, int column, sbyte value) {
            using var formulaMarks = DeferDefinedNameFormulaMarksForValueWrite();
            if (TrySetPendingDirectCellValue(row, column, value)) {
                return;
            }

            using var preserveFastSaveState = _excelDocument.PreserveDirectDataSetFastSaveStateForExternalCellMutation(this, row, column);
            if (HasCellValueWriteAccess) {
                MaterializeDeferredDataSetImportIfNeeded();
                CellNumberTextValueCore(row, column, InvariantNumberText.Get(value));
                return;
            }

            MaterializeDeferredDataSetImportIfNeeded();
            var lck = _excelDocument.EnsureLock();
            lck.EnterWriteLock();
            try {
                CellNumberTextValueCore(row, column, InvariantNumberText.Get(value));
            } finally {
                lck.ExitWriteLock();
            }
        }

        /// <inheritdoc cref="CellValue(int,int,object)" />
#if NETCOREAPP3_0_OR_GREATER
        [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.AggressiveOptimization)]
#endif
        internal void CellValue(int row, int column, bool value) {
            if (TryDeferCellValue(row, column, value)) return;
            using var formulaMarks = DeferDefinedNameFormulaMarksForValueWrite();
            if (TrySetPendingDirectCell(row, column, ExcelBufferedCell.Boolean(value))) {
                return;
            }

            using var preserveFastSaveState = _excelDocument.PreserveDirectDataSetFastSaveStateForExternalCellMutation(this, row, column);
            if (HasCellValueWriteAccess) {
                MaterializeDeferredDataSetImportIfNeeded();
                CellBooleanValueCore(row, column, value);
                return;
            }

            MaterializeDeferredDataSetImportIfNeeded();
            var lck = _excelDocument.EnsureLock();
            lck.EnterWriteLock();
            try {
                CellBooleanValueCore(row, column, value);
            } finally {
                lck.ExitWriteLock();
            }
        }

        /// <summary>
        /// Sets a formula in the specified cell while preserving any existing value as its cached result.
        /// </summary>
        /// <remarks>
        /// Cached formula values are part of the workbook contract and are intentionally retained. This method is
        /// not a secure-erasure or redaction API; callers removing sensitive historic content should rebuild the
        /// workbook from approved data rather than relying on an in-place formula mutation.
        /// </remarks>
        /// <param name="row">The 1-based row index.</param>
        /// <param name="column">The 1-based column index.</param>
        /// <param name="formula">The formula expression.</param>
        internal void CellFormula(int row, int column, string formula) {
            if (IsDynamicArrayFormula(formula)) {
                string address = ExcelA1.CellReference(row, column);
                SetArrayFormulaCore(address + ":" + address, formula, dynamic: true, replaceAnchor: true);
                return;
            }
            if (TrySetPendingDirectCellFormula(row, column, formula)) {
                return;
            }

            using var preserveFastSaveState = _excelDocument.PreserveDirectDataSetFastSaveStateForExternalCellMutation(this, row, column);
            if (HasCellValueWriteAccess) {
                MaterializeDeferredDataSetImportIfNeeded();
                CellFormulaCore(row, column, formula);
                return;
            }

            MaterializeDeferredDataSetImportIfNeeded();

            var lck = _excelDocument.EnsureLock();
            lck.EnterWriteLock();
            try {
                CellFormulaCore(row, column, formula);
            } finally {
                lck.ExitWriteLock();
            }
        }

        /// <summary>Whether a cell formula spills its result over the cells beside and below it.</summary>
        internal static bool IsDynamicArrayFormula(string formula) =>
            formula.IndexOf('(') >= 0
            && ExcelFormulaExpressionParser.TryParseFunctionCall(formula, out var call)
            && GetArrayFunctionName(call!.Name) is "UNIQUE" or "SORT" or "SORTBY" or "FILTER" or "SEQUENCE" or "RANDARRAY"
                or "VSTACK" or "HSTACK" or "TEXTSPLIT" or "TAKE" or "DROP" or "CHOOSECOLS" or "CHOOSEROWS"
                or "MAP" or "SCAN" or "BYROW" or "BYCOL" or "MAKEARRAY" or "TOCOL" or "TOROW"
                or "WRAPROWS" or "WRAPCOLS" or "EXPAND" or "TRIMRANGE" or "GROUPBY" or "PIVOTBY";
    }
}
