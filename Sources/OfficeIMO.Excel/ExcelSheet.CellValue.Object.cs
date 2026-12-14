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
    }
}
