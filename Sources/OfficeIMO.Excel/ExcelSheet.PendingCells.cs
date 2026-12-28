using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;

namespace OfficeIMO.Excel {
    /// <summary>Reads and structural edits of cells still in the pending cell buffer, which leave them there.</summary>
    public partial class ExcelSheet {
        /// <summary>
        /// Brings recorded changes and a pending data set import into the workbook. Cells in pending buffers stay there,
        /// so the caller has to look for them.
        /// </summary>
        private void MaterializeDeferredDataSetImportKeepingPendingCells() {
            _excelDocument.OpenDeferredPackageBeforeReadingRecordedChanges();
            if (_excelDocument.HasUnmaterializedDirectDataSetRows) MaterializeDirectDataSetImportIfNeeded();
        }

        /// <summary>The buffer holding this worksheet's cells, which another wrapper of the worksheet may own.</summary>
        private ExcelCellValueBuffer? FindPendingCells() {
            if (_pendingCellValueDirectSaveBuffer != null || !_excelDocument.HasPendingDirectCellValues) return _pendingCellValueDirectSaveBuffer;
            ExcelPartRef part = ExcelPartRef.WorksheetForMetadata(this);
            foreach (ExcelSheet owner in _excelDocument.PendingDirectCellValueSheets) {
                if (ExcelPartRef.WorksheetForMetadata(owner) == part) return owner._pendingCellValueDirectSaveBuffer;
            }

            return null;
        }

        /// <summary>
        /// Finds a cell only the buffer holds. The worksheet answers for every other cell, the first buffered ones
        /// included. Call it under the workbook lock.
        /// </summary>
        private bool TryGetPendingCell(int row, int column, out ExcelBufferedCell cell) {
            ExcelCellValueBuffer? buffer = FindPendingCells();
            int index = buffer?.FindCell(row, column) ?? -1;
            if (index < 0 || buffer!.IsMirrored(index)) {
                cell = default;
                return false;
            }

            cell = buffer.GetCell(index);
            return true;
        }

        /// <summary>
        /// Reads a buffered cell as the worksheet would give it back. Returns false for the less common value types,
        /// which are read from the worksheet.
        /// </summary>
        private bool TryReadPendingCell(in ExcelBufferedCell cell, out ExcelCellData data) {
            switch (cell.Kind) {
                case ExcelBufferedCellKind.Text:
                    data = new ExcelCellData(ExcelCellDataKind.Text, cell.Reference, cachedText: (string)cell.Reference!);
                    return true;
                case ExcelBufferedCellKind.StyleOnly:
                case ExcelBufferedCellKind.Blank:
                    data = new ExcelCellData(ExcelCellDataKind.Blank, null);
                    return true;
                case ExcelBufferedCellKind.Boolean:
                    bool boolean = cell.Bits != 0L;
                    data = new ExcelCellData(ExcelCellDataKind.Boolean, boolean, cachedText: boolean ? "1" : "0");
                    return true;
                case ExcelBufferedCellKind.Formula:
                    data = new ExcelCellData(ExcelCellDataKind.Formula, null, (string)cell.Reference!, null);
                    return true;
                default:
                    if (TryReadPendingNumber(cell, out double number)) {
                        data = new ExcelCellData(ExcelCellDataKind.Number, number, cachedText: InvariantNumberText.Get(number));
                        return true;
                    }
                    data = default!;
                    return false;
            }
        }

        /// <summary>Reads a buffered number or date as the number the worksheet stores for it.</summary>
        private bool TryReadPendingNumber(in ExcelBufferedCell cell, out double number) {
            switch (cell.Kind) {
                case ExcelBufferedCellKind.Int32:
                case ExcelBufferedCellKind.Int64:
                    number = cell.Bits;
                    return true;
                case ExcelBufferedCellKind.Number:
                    // Worksheets store negative zero as 0; adding zero drops the sign.
                    number = cell.NumberValue + 0d;
                    return !double.IsNaN(number) && !double.IsInfinity(number);
                case ExcelBufferedCellKind.DateTime:
                    number = ExcelDateSystemConverter.ToSerial(cell.DateTimeValue, _excelDocument.DateSystem) + 0d;
                    return true;
                default:
                    number = 0d;
                    return false;
            }
        }

        /// <summary>
        /// Lets a row insertion move the cells where they are buffered. A table or pivot table brings cells of its own
        /// into such an edit, so with one the cells go to the worksheet first.
        /// </summary>
        private bool CanShiftPendingCells() =>
            _excelDocument.HasPendingDirectCellValues
            && !_excelDocument.HasUnmaterializedDirectDataSetRows
            && !HasTableDefinitions
            && !GetWorkbookPivotCacheDefinitionParts().Any();

        /// <summary>
        /// Moves this worksheet's buffered cells for inserted rows and adjusts the formulas in every buffer, as the edit
        /// does for the cells in worksheets.
        /// </summary>
        private void ShiftPendingCellsDown(int firstRow, int count) {
            if (!_excelDocument.HasPendingDirectCellValues) return;
            ExcelPartRef edited = ExcelPartRef.WorksheetForMetadata(this);
            foreach (ExcelSheet owner in _excelDocument.PendingDirectCellValueSheets) {
                if (owner._pendingCellValueDirectSaveBuffer is not { } buffer) continue;
                bool isEdited = ExcelPartRef.WorksheetForMetadata(owner) == edited;
                if (isEdited) buffer.ShiftRows(firstRow, count);
                buffer.RewriteFormulas(formula =>
                    RewriteShiftedFormulaReferences(formula, firstRow, count, Name, rewriteUnqualifiedReferences: isEdited));
            }
        }
    }
}
