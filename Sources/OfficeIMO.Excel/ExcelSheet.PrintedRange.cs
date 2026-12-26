using OfficeIMO.Excel.OpenXml;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        /// <summary>
        /// Leaves out the last rows and columns of <paramref name="usedRange"/> that print nothing: their cells are blank and have
        /// no fill or border. Rows and columns of tables, conditional formats and sparklines stay.
        /// </summary>
        internal string TrimBlankEnd(string usedRange, CancellationToken cancellationToken) {
            if (!ExcelA1.TryParseRange(usedRange, out int firstRow, out int firstColumn, out int usedLastRow, out int usedLastColumn)) return usedRange;
            if (_excelDocument.SourceLayout?.PrintedEnds.TryGetValue(Name, out (int Row, int Column) end) == true) {
                usedLastRow = Math.Max(firstRow, Math.Min(usedLastRow, end.Row));
                usedLastColumn = Math.Max(firstColumn, Math.Min(usedLastColumn, end.Column));
                usedRange = ExcelA1.CellReference(firstRow, firstColumn) + ":" + ExcelA1.CellReference(usedLastRow, usedLastColumn);
            }
            int lastRow = firstRow, lastColumn = firstColumn;
            using (Locking.ReadScope read = EnterCellReadLock()) {
                var visibleStyles = new Dictionary<uint, bool>();
                foreach (ExcelWorksheetScan.CellValueView cell in ExcelWorksheetScan.ReadCells(GetOrCreateSheetData())) {
                    cancellationToken.ThrowIfCancellationRequested();
                    if (cell.RowIndex <= lastRow && cell.Column <= lastColumn || cell.RowIndex > usedLastRow || cell.Column > usedLastColumn) continue;
                    if (string.IsNullOrEmpty(cell.ValueText) && cell.FormulaText == null && cell.InlineString.IsNone) {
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
            foreach (string ranges in GetTables().Select(static table => table.Range)
                         .Concat(GetConditionalFormattingRules().Select(static rule => rule.Range))
                         .Concat(GetSparklines().Select(static sparkline => sparkline.LocationRange))) {
                foreach (string range in ranges.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries)) {
                    if (!ExcelA1.TryParseRange(range.IndexOf(':') < 0 ? range + ":" + range : range, out _, out _, out int row, out int column)) continue;
                    lastRow = Math.Max(lastRow, Math.Min(row, usedLastRow));
                    lastColumn = Math.Max(lastColumn, Math.Min(column, usedLastColumn));
                }
            }
            return ExcelA1.CellReference(firstRow, firstColumn) + ":" + ExcelA1.CellReference(lastRow, lastColumn);
        }
    }
}
