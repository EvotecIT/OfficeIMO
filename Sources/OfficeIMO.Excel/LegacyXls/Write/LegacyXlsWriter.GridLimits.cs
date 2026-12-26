using OfficeIMO.Core.Internal;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel.LegacyXls.Write {
    internal static partial class LegacyXlsWriter {
        internal const int Biff8MaxRows = 65536;
        internal const int Biff8MaxColumns = 256;

        private static Exception CreateOutsideGridException() =>
            OfficeBinaryWriteRefusal.Unwritable("Native XLS saving supports the BIFF8 worksheet limit of 65,536 rows and 256 columns.");

        /// <summary>Refuses a cell with a value or formula outside the BIFF8 grid. A blank cell is lost formatting only when its style shows.</summary>
        private static void LeaveOutBlankCellOutsideGrid(ExcelSheet sheet, OfficeXmlNode cell, uint row, int column, LegacyXlsStyleTable styleTable) {
            if (cell.Child(ViewNamespace, "f").Exists
                || cell.Child(ViewNamespace, "is").Exists
                || ReadCellScalarText(cell.Child(ViewNamespace, "v")).Length != 0) {
                throw CreateOutsideGridException();
            }

            if (styleTable.ShowsOnBlankCells(ReadCellStyleIndex(cell))) {
                OmitFormattingOutsideGrid(sheet, ExcelA1.CellReference(checked((int)row), column));
            }
        }

        /// <summary>
        /// Widths, visibility and outlines of columns past IV have nothing to act on, because those columns have no cells.
        /// A fill or border does show there, unless it is the format of the last BIFF8 column running to the end of the sheet.
        /// </summary>
        private static void LeaveOutColumnFormattingOutsideGrid(ExcelSheet sheet, IReadOnlyList<ExcelColumnInfo> columns, LegacyXlsStyleTable styleTable) {
            ExcelColumnInfo? lastColumn = columns.LastOrDefault(static column =>
                column.StartIndex <= Biff8MaxColumns && column.EndIndex >= Biff8MaxColumns);
            int continuedTo = lastColumn?.EndIndex ?? 0;
            int previousEnd = 0;
            bool overlapping = false;
            foreach (ExcelColumnInfo column in columns.OrderBy(static column => column.StartIndex)) {
                if (column.StartIndex == continuedTo + 1 && column.StyleIndex == lastColumn?.StyleIndex) continuedTo = column.EndIndex;
                overlapping |= column.StartIndex <= previousEnd;
                previousEnd = Math.Max(previousEnd, column.EndIndex);
            }
            // Where definitions overlap, the first in the file decides, so a run of one format cannot be told from its ranges.
            bool continuesToTheEnd = !overlapping && continuedTo >= ExcelA1.MaxColumns;
            foreach (ExcelColumnInfo column in columns) {
                if (column.EndIndex <= Biff8MaxColumns || !styleTable.ShowsOnBlankCells(column.StyleIndex)) continue;
                if (continuesToTheEnd && lastColumn!.StyleIndex == column.StyleIndex) continue;
                OmitFormattingOutsideGrid(sheet, ExcelA1.ColumnIndexToLetters(Math.Max(column.StartIndex, Biff8MaxColumns + 1))
                    + ":" + ExcelA1.ColumnIndexToLetters(column.EndIndex));
            }
        }

        private static void OmitFormattingOutsideGrid(ExcelSheet sheet, string reference) =>
            OmitOrRefuse(LegacyXlsWritePreflight.Codes.Style, sheet,
                $"Native XLS saving can't keep fills or borders outside the 65,536 rows and 256 columns of worksheet '{sheet.Name}'.", reference);
    }
}
