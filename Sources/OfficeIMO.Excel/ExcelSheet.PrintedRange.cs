using OfficeIMO.Excel.OpenXml;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        /// <summary>
        /// Leaves out the last rows and columns of <paramref name="usedRange"/> that print nothing: their cells are blank and have
        /// no fill or border. Rows and columns of tables, conditional formats and sparklines stay.
        /// </summary>
        internal string TrimBlankEnd(string usedRange, CancellationToken cancellationToken) {
            if (!ExcelA1.TryParseRange(usedRange, out int firstRow, out int firstColumn, out int usedLastRow, out int usedLastColumn)) return usedRange;
            // Fills and borders end with the pages of the source file. Values print wherever they are.
            (int Row, int Column) paintedEnd = (usedLastRow, usedLastColumn);
            if (_excelDocument.SourceLayout?.PrintedEnds.TryGetValue(Name, out (int Row, int Column) printedEnd) == true) paintedEnd = printedEnd;
            int lastRow = firstRow, lastColumn = firstColumn;
            using (Locking.ReadScope read = EnterCellReadLock()) {
                var visibleStyles = new Dictionary<uint, bool>();
                foreach (ExcelWorksheetScan.CellValueView cell in ExcelWorksheetScan.ReadCells(GetOrCreateSheetData())) {
                    cancellationToken.ThrowIfCancellationRequested();
                    if (cell.RowIndex <= lastRow && cell.Column <= lastColumn || cell.RowIndex > usedLastRow || cell.Column > usedLastColumn) continue;
                    if (string.IsNullOrEmpty(cell.ValueText) && cell.FormulaText == null && cell.InlineString.IsNone) {
                        if (cell.RowIndex > paintedEnd.Row || cell.Column > paintedEnd.Column) continue;
                        uint index = cell.StyleIndex ?? 0U;
                        if (!visibleStyles.TryGetValue(index, out bool visible)) {
                            ExcelCellStyleInfo style = GetCellStyleByIndex(index);
                            visible = ExcelTableHeaderVisualStyleResolver.HasDirectFill(style) || style.Border != null;
                            visibleStyles.Add(index, visible);
                        }
                        if (!visible) continue;
                    }
                    lastRow = Math.Max(lastRow, cell.RowIndex);
                    lastColumn = Math.Max(lastColumn, cell.Column);
                    if (lastRow >= usedLastRow && lastColumn >= usedLastColumn) return usedRange;
                }
            }
            foreach ((string ranges, (int Row, int Column) end) in GetTables().Select(table => (table.Range, (usedLastRow, usedLastColumn)))
                         .Concat(GetConditionalFormattingRules().Select(rule => (rule.Range, paintedEnd)))
                         .Concat(GetSparklines().Select(sparkline => (sparkline.LocationRange, (usedLastRow, usedLastColumn))))) {
                foreach (string range in ranges.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries)) {
                    if (!ExcelA1.TryParseRange(range.IndexOf(':') < 0 ? range + ":" + range : range, out _, out _, out int row, out int column)) continue;
                    lastRow = Math.Max(lastRow, Math.Min(row, end.Row));
                    lastColumn = Math.Max(lastColumn, Math.Min(column, end.Column));
                }
            }
            return ExcelA1.CellReference(firstRow, firstColumn) + ":" + ExcelA1.CellReference(lastRow, lastColumn);
        }

        /// <summary>The last row and column with a stored cell, and how many cells are stored.</summary>
        internal (int LastRow, int LastColumn, long Count) MeasureStoredCells() {
            ExcelWorksheetGrid grid = GetWorksheetGridIncludingPendingCells();
            int lastRow = 0, lastColumn = 0;
            long count = 0;
            using (Locking.ReadScope read = EnterCellReadLock()) {
                foreach (ExcelWorksheetScan.CellValueView cell in ExcelWorksheetScan.ReadCells(grid)) {
                    lastRow = Math.Max(lastRow, cell.RowIndex);
                    lastColumn = Math.Max(lastColumn, cell.Column);
                    count++;
                }
            }
            return (lastRow, lastColumn, count);
        }

        /// <summary>How many cells of a range are stored, with a value or only a style.</summary>
        internal long CountStoredCells(int firstRow, int firstColumn, int lastRow, int lastColumn, CancellationToken cancellationToken) =>
            CountStoredCells(new[] { (firstRow, firstColumn, lastRow, lastColumn) }, cancellationToken);

        /// <summary>How many cells the ranges store together, read in one pass. A cell in several ranges counts for each.</summary>
        internal long CountStoredCells(IReadOnlyList<(int FirstRow, int FirstColumn, int LastRow, int LastColumn)> ranges, CancellationToken cancellationToken) {
            ExcelWorksheetGrid grid = GetWorksheetGridIncludingPendingCells();
            var rowRanges = new List<(int FirstColumn, int LastColumn)>();
            long count = 0, read = 0;
            int row = 0;
            using (EnterCellReadLock()) {
                foreach (ExcelWorksheetScan.CellValueView cell in ExcelWorksheetScan.ReadCells(grid)) {
                    if ((++read & 4095) == 0) cancellationToken.ThrowIfCancellationRequested();
                    if (cell.RowIndex != row) {
                        row = cell.RowIndex;
                        rowRanges.Clear();
                        foreach (var range in ranges) {
                            if (row >= range.FirstRow && row <= range.LastRow) rowRanges.Add((range.FirstColumn, range.LastColumn));
                        }
                    }
                    foreach (var columns in rowRanges) {
                        if (cell.Column >= columns.FirstColumn && cell.Column <= columns.LastColumn) count++;
                    }
                }
            }
            return count;
        }

        /// <summary>The stored cells that areas cover, in worksheet order.</summary>
        internal List<(int Row, int Column)> ListStoredCells(ExcelCellAreas areas) {
            ExcelWorksheetGrid grid = GetWorksheetGridIncludingPendingCells();
            var cells = new List<(int Row, int Column)>();
            using (Locking.ReadScope read = EnterCellReadLock()) {
                foreach (ExcelWorksheetScan.CellValueView cell in ExcelWorksheetScan.ReadCells(grid)) {
                    if (areas.Contains(cell.RowIndex, cell.Column)) cells.Add((cell.RowIndex, cell.Column));
                }
            }
            return cells;
        }
    }
}
