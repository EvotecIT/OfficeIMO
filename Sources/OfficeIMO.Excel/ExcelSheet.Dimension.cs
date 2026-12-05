using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        internal static string ComputeSheetDimensionReference(ExcelWorksheetGrid sheetData) {
            int minRow = int.MaxValue;
            int maxRow = 0;
            int minCol = int.MaxValue;
            int maxCol = 0;
            int previousRowIndex = 0;
            foreach (ExcelGridRow row in sheetData.Rows) {
                uint? declaredRowIndex = row.RowIndex;
                int rowIndex = declaredRowIndex is < 1U or > ExcelA1.MaxRows
                    ? 0
                    : ExcelWorksheetCoordinates.GetRowIndex(row.Markup, ref previousRowIndex);
                if (row.CompactCount > 0 && rowIndex > 0) {
                    int firstColumn = row.CompactCellAt(0).Column;
                    int lastColumn = row.CompactCellAt(row.CompactCount - 1).Column;
                    minRow = Math.Min(minRow, rowIndex);
                    maxRow = Math.Max(maxRow, rowIndex);
                    minCol = Math.Min(minCol, firstColumn);
                    maxCol = Math.Max(maxCol, lastColumn);
                }

                int cellOrdinal = 0;
                int nextColumnIndex = 1;
                int compactIndex = 0;
                foreach (ExcelGridCell cell in row.MarkupCellsBesideStoredFormulas) {
                    if (compactIndex < row.CompactCount) {
                        int preceding = row.CompactsBefore(cell);
                        if (preceding > compactIndex) {
                            cellOrdinal += preceding - compactIndex;
                            compactIndex = preceding;
                            nextColumnIndex = row.CompactCellAt(compactIndex - 1).Column + 1;
                        }
                    }
                    cellOrdinal++;
                    int resolvedRow = rowIndex;
                    int resolvedCol = 0;

                    var cref = cell.Reference;
                    if (ExcelA1.TryParseCellReferenceFast(cref, out int parsedRow, out int parsedCol)) {
                        if (parsedRow > 0) {
                            resolvedRow = parsedRow;
                        }
                        if (parsedCol > 0) {
                            resolvedCol = parsedCol;
                        }
                    }
                    if (resolvedCol <= 0) {
                        resolvedCol = string.IsNullOrEmpty(cref) ? nextColumnIndex : cellOrdinal;
                    }
                    nextColumnIndex = resolvedCol + 1;

                    if (resolvedRow <= 0 || resolvedRow > ExcelA1.MaxRows || resolvedCol <= 0 || resolvedCol > ExcelA1.MaxColumns) continue;

                    if (resolvedRow < minRow) minRow = resolvedRow;
                    if (resolvedRow > maxRow) maxRow = resolvedRow;
                    if (resolvedCol < minCol) minCol = resolvedCol;
                    if (resolvedCol > maxCol) maxCol = resolvedCol;
                }
            }

            if (maxRow == 0 || maxCol == 0) {
                return "A1";
            }

            string start = ExcelA1.CellReference(minRow, minCol);
            string end = ExcelA1.CellReference(maxRow, maxCol);
            return start == end ? start : start + ":" + end;
        }

        private string ComputeCurrentWorksheetDimension() => ComputeSheetDimensionReference(GetOrCreateSheetData());

        /// <summary>
        /// Updates the SheetDimension element to reflect the current used range.
        /// Helps avoid rare "dimension" repair messages in Excel when generating sheets programmatically.
        /// </summary>
        internal void UpdateSheetDimension() => SetSheetDimensionReference(ComputeCurrentWorksheetDimension());

        private void SetSheetDimensionReference(string reference) {
            const int ns = OfficeXmlNamespaces.SpreadsheetML;
            OfficeXmlNode worksheet = WorksheetMetadataRoot;
            OfficeXmlNode dimension = worksheet.Child(ns, "dimension");
            if (dimension.IsNone) dimension = InsertWorksheetElement(worksheet, "dimension");
            for (OfficeXmlNode extra = dimension.NextSiblingNamed(ns, "dimension"); extra.Exists;) {
                OfficeXmlNode next = extra.NextSiblingNamed(ns, "dimension");
                extra.Remove();
                extra = next;
            }
            dimension.SetAttribute("ref", reference);
        }
    }
}
