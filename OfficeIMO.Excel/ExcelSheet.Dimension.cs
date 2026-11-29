using OfficeIMO.OpenXml.Internal;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Spreadsheet;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        internal static string ComputeSheetDimensionReference(object? worksheet) =>
            ComputeSheetDimensionReference((Worksheet?)worksheet ?? throw new InvalidOperationException("Worksheet is null."));

        internal static string ComputeSheetDimensionReference(Worksheet worksheet) {
            var sheetData = worksheet.GetFirstChild<SheetData>();
            if (sheetData == null) {
                return "A1";
            }

            int minRow = int.MaxValue;
            int maxRow = 0;
            int minCol = int.MaxValue;
            int maxCol = 0;
            int previousRowIndex = 0;

            for (OpenXmlElement? rowElement = sheetData.FirstChild; rowElement != null; rowElement = rowElement.NextSibling()) {
                if (rowElement is not Row row) continue;
                uint? declaredRowIndex = row.RowIndex?.Value;
                int rowIndex = declaredRowIndex.HasValue && (declaredRowIndex.Value < 1U || declaredRowIndex.Value > ExcelA1.MaxRows)
                    ? 0
                    : ExcelWorksheetCoordinates.GetRowIndex(OfficeXmlNode.FromSdk(row), ref previousRowIndex);
                // Stored cells sit on their row in column order; the row's DOM cells are read without merging them in.
                bool stored = row is ExcelStoredRow storedRow && storedRow.IsStoreAvailable && storedRow.HasOrderedCells;
                if (stored && rowIndex > 0) {
                    var storedCells = ((ExcelStoredRow)row).Cells!;
                    int firstColumn = storedCells[0].Column, lastColumn = storedCells[((ExcelStoredRow)row).StoredCount - 1].Column;
                    if (rowIndex < minRow) minRow = rowIndex;
                    if (rowIndex > maxRow) maxRow = rowIndex;
                    if (firstColumn < minCol) minCol = firstColumn;
                    if (lastColumn > maxCol) maxCol = lastColumn;
                }
                using var rawAccess = ExcelStoredRow.BeginRawAccessIf(stored);
                if (!row.HasChildren) continue;

                int cellOrdinal = 0;
                int nextColumnIndex = 1;
                for (OpenXmlElement? cellElement = row.FirstChild; cellElement != null; cellElement = cellElement.NextSibling()) {
                    if (cellElement is not Cell cell) continue;
                    cellOrdinal++;
                    int resolvedRow = rowIndex;
                    int resolvedCol = 0;

                    var cref = cell.CellReference?.Value;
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

        private string ComputeCurrentWorksheetDimension() => ComputeSheetDimensionReference(WorksheetRoot);

        /// <summary>
        /// Updates the SheetDimension element to reflect the current used range.
        /// Helps avoid rare "dimension" repair messages in Excel when generating sheets programmatically.
        /// </summary>
        internal void UpdateSheetDimension() {
            var ws = WorksheetRoot;
            var dimensions = ws.Elements<SheetDimension>().ToList();
            SheetDimension? dimEl = dimensions.FirstOrDefault();
            foreach (var extraDimension in dimensions.Skip(1).ToList()) {
                extraDimension.Remove();
            }

            string reference = ComputeSheetDimensionReference(ws);

            if (dimEl == null) {
                InsertSheetDimensionInSchemaOrder(ws, new SheetDimension { Reference = reference });
            } else {
                dimEl.Reference = reference;
            }
        }

        private static void InsertSheetDimensionInSchemaOrder(Worksheet worksheet, SheetDimension dimension) {
            var sheetProperties = worksheet.GetFirstChild<SheetProperties>();
            if (sheetProperties != null) {
                worksheet.InsertAfter(dimension, sheetProperties);
                return;
            }

            worksheet.PrependChild(dimension);
        }
    }
}
