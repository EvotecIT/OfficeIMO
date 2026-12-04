namespace OfficeIMO.Excel {
    public partial class ExcelSheet {

        /// <summary>
        /// Sets the specified value into a cell, inferring the data type.
        /// </summary>
        /// <param name="row">The 1-based row index.</param>
        /// <param name="column">The 1-based column index.</param>
        /// <param name="value">The value to assign.</param>
        internal void CellValue(int row, int column, object? value) {
            if (TryDeferBoxedCellValue(row, column, value)) return;
            if (TrySetPendingDirectCellValue(row, column, value)) {
                return;
            }

            using var preserveFastSaveState = _excelDocument.PreserveDirectDataSetFastSaveStateForExternalCellMutation(this, row, column);
            if (HasCellValueWriteAccess) {
                CellValueCore(row, column, value);
                return;
            }

            MaterializeDeferredDataSetImportIfNeeded();
            var lck = _excelDocument.EnsureLock();
            lck.EnterWriteLock();
            try {
                CellValueCoreNoMaterialize(row, column, value);
            } finally {
                lck.ExitWriteLock();
            }
        }

        /// <summary>
        /// Sets the value of a cell using a nullable struct.
        /// </summary>
        /// <typeparam name="T">The value type.</typeparam>
        /// <param name="row">The 1-based row index.</param>
        /// <param name="column">The 1-based column index.</param>
        /// <param name="value">The nullable value to assign.</param>
        internal void CellValue<T>(int row, int column, T? value) where T : struct {
            object? boxedValue = value;
            if (TrySetPendingDirectCellValue(row, column, boxedValue)) {
                return;
            }

            using var preserveFastSaveState = _excelDocument.PreserveDirectDataSetFastSaveStateForExternalCellMutation(this, row, column);
            if (HasCellValueWriteAccess) {
                MaterializeDeferredDataSetImportIfNeeded();
                CellValueCore(row, column, boxedValue);
                return;
            }

            MaterializeDeferredDataSetImportIfNeeded();
            var lck = _excelDocument.EnsureLock();
            lck.EnterWriteLock();
            try {
                CellValueCoreNoMaterialize(row, column, boxedValue);
            } finally {
                lck.ExitWriteLock();
            }
        }
    }
}
