namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        /// <summary>Resolves a native cell without requiring its optional coordinate attributes.</summary>
        private bool TryGetEffectiveCellCoordinates(ExcelGridCell target, out int rowIndex, out int columnIndex) {
            if (ExcelA1.TryParseCellReferenceFast(target.Reference, out rowIndex, out columnIndex)) return true;
            rowIndex = columnIndex = 0;
            if (target.Row is not ExcelGridRow targetRow) return false;
            uint effectiveRow = targetRow.RowIndex ?? 0U;
            if (effectiveRow == 0U) {
                uint previous = 0U;
                bool found = false;
                foreach (ExcelGridRow row in GetOrCreateSheetData()?.Rows ?? Enumerable.Empty<ExcelGridRow>()) {
                    effectiveRow = GetEffectiveRowIndex(row, previous);
                    if (ReferenceEquals(row, targetRow)) { found = true; break; }
                    previous = effectiveRow;
                }
                if (!found) return false;
            }
            int previousColumn = 0;
            foreach (ExcelGridCell cell in targetRow.Cells()) {
                int column = ExcelA1.TryParseCellReferenceFast(cell.Reference, out _, out int explicitColumn)
                    ? explicitColumn : checked(previousColumn + 1);
                if (ReferenceEquals(cell, target)) {
                    rowIndex = checked((int)effectiveRow);
                    columnIndex = column;
                    return true;
                }
                previousColumn = column;
            }
            return false;
        }

        private IEnumerable<(ExcelGridCell Cell, int Row, int Column)> EnumerateCellsWithEffectiveCoordinates() {
            uint previousRow = 0U;
            foreach (ExcelGridRow row in GetOrCreateSheetData()?.Rows
                ?? Enumerable.Empty<ExcelGridRow>()) {
                uint effectiveRow = GetEffectiveRowIndex(row, previousRow);
                int previousColumn = 0;
                foreach (ExcelGridCell cell in row.Cells()) {
                    int cellRow;
                    int cellColumn;
                    if (ExcelA1.TryParseCellReferenceFast(cell.Reference, out int explicitRow, out int explicitColumn)) {
                        cellRow = explicitRow;
                        cellColumn = explicitColumn;
                    } else {
                        cellRow = checked((int)effectiveRow);
                        cellColumn = checked(previousColumn + 1);
                    }
                    previousColumn = cellColumn;
                    yield return (cell, cellRow, cellColumn);
                }
                previousRow = effectiveRow;
            }
        }

        /// <summary>
        /// Gets the coordinates of every cell, stored or DOM, in row order, for walks that need no cell element.
        /// Stored cells always carry their row's explicit index.
        /// </summary>
        private IEnumerable<(int Row, int Column)> EnumerateCellCoordinates() {
            uint previousRow = 0U;
            foreach (ExcelGridRow row in GetOrCreateSheetData()?.Rows
                ?? Enumerable.Empty<ExcelGridRow>()) {
                uint effectiveRow = GetEffectiveRowIndex(row, previousRow);
                foreach ((int Row, int Column) item in EnumerateRowCoordinates(row, checked((int)effectiveRow))) {
                    yield return item;
                }
                previousRow = effectiveRow;
            }
        }

        private static IEnumerable<(int Row, int Column)> EnumerateRowCoordinates(ExcelGridRow row, int rowIndex) {
            int compact = 0;
            int nextColumn = 1;
            foreach (ExcelGridCell cell in row.MarkupCells) {
                int preceding = row.CompactsBefore(cell);
                while (compact < preceding) {
                    int compactColumn = row.CompactCellAt(compact++).Column;
                    nextColumn = compactColumn + 1;
                    yield return (rowIndex, compactColumn);
                }
                int column = ExcelWorksheetCoordinates.GetColumnIndex(cell.Reference, ref nextColumn);
                if (!ExcelA1.TryParseCellReferenceFast(cell.Reference, out int explicitRow, out _)) explicitRow = rowIndex;
                yield return (explicitRow, column);
            }
            while (compact < row.CompactCount) yield return (rowIndex, row.CompactCellAt(compact++).Column);
        }

        private static bool RowHasCells(ExcelGridRow row) => row.CompactCount > 0 || row.MarkupCells.Count > 0;

        private static List<ExcelGridCell> GetDomCells(ExcelGridRow row) => new List<ExcelGridCell>(row.MarkupCells);

        /// <summary>
        /// Rewrites a row the grid loader flagged for non-canonical DOM cells as Excel's recovery writes it: every cell
        /// gets the canonical reference of the column the read rule places it at, and the cells are put in column order.
        /// The row is canonical afterwards, so later reads and writes take the ordinary ordered path. Other rows are
        /// left as they are; returns whether the row was rewritten.
        /// </summary>
        private static bool NormalizeReadRuleRow(ExcelGridRow row) {
            if (row.HasOrderedCells
                || row.RowIndex is not uint rowIndex || rowIndex == 0U) {
                return false;
            }

            // Stored cells precede the first unordered DOM cell, so the merged row keeps the order read.
            var cells = new List<(ExcelGridCell Cell, int Column)>();
            bool ordered = true;
            int nextColumn = 1;
            {
                foreach (ExcelGridCell cell in row.Cells()) {
                    string? reference = cell.Reference;
                    int column = ExcelWorksheetCoordinates.GetColumnIndex(cell.Reference, ref nextColumn);
                    if (string.IsNullOrEmpty(reference) || ExcelA1.ParseColumnIndexFromCellReferenceFast(reference) <= 0) {
                        cell.Reference = ExcelA1.CellReference(checked((int)rowIndex), column);
                    }
                    if (cells.Count > 0 && cells[cells.Count - 1].Column > column) ordered = false;
                    cells.Add((cell, column));
                }

                if (!ordered) {
                    // A stable sort keeps cells that share a column in the order read.
                    var sorted = cells.Select((item, index) => (item.Cell, item.Column, index))
                        .OrderBy(item => item.Column).ThenBy(item => item.index).ToList();
                    foreach ((ExcelGridCell cell, _) in cells) cell.Remove();
                    foreach (var item in sorted) {
                        row.Append(item.Cell);
                    }
                }
            }
            row.HasOrderedCells = true;
            return true;
        }

        private void NormalizeImplicitCellReferences(bool preserveImplicitRowIndexes = false) {
            uint previousRow = 0U;
            foreach (ExcelGridRow row in GetOrCreateSheetData()?.Rows
                ?? Enumerable.Empty<ExcelGridRow>()) {
                uint effectiveRow = GetEffectiveRowIndex(row, previousRow);
                if (!preserveImplicitRowIndexes) row.RowIndex = effectiveRow;
                int previousColumn = 0;
                // A flagged row is rewritten canonical first; then a stored row's DOM cells all have explicit
                // references, and stored cells take theirs from the row.
                NormalizeReadRuleRow(row);
                foreach (ExcelGridCell cell in row.MarkupCells) {
                    if (ExcelA1.TryParseCellReferenceFast(cell.Reference, out _, out int explicitColumn)) {
                        previousColumn = explicitColumn;
                        continue;
                    }
                    int column = checked(previousColumn + 1);
                    if (column > ExcelA1.MaxColumns) {
                        throw new InvalidOperationException(
                            "Implicit worksheet cell order exceeds Excel's column limit.");
                    }
                    cell.Reference = ExcelA1.CellReference(checked((int)effectiveRow), column);
                    previousColumn = column;
                }
                previousRow = effectiveRow;
            }
        }
    }
}
