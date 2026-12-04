using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.Excel {
    internal sealed partial class ExcelPackageStructureValidator {
        private void ValidateWorksheet(OfficeXmlNode worksheet, string partName, int styleCount, int? sharedStringCount) {
            if (!worksheet.Is(Spreadsheet, "worksheet")) {
                Report("worksheet-root", partName, null, "The worksheet part has no SpreadsheetML worksheet root.");
                return;
            }

            if (_validateDocumentMarkup) {
                if (ExcelSheet.FindOutOfOrderWorksheetElement(worksheet) is { } outOfOrder)
                    Report("worksheet-order", partName, "/worksheet", $"The worksheet contains an out-of-order '{outOfOrder}' element.");

                ValidateWorksheetPrintSettings(worksheet, partName);
                ValidateConditionalFormatColors(worksheet, partName);
            }

            OfficeXmlNode data = worksheet.Child(Spreadsheet, "sheetData");
            if (data.IsNone || data.NextSiblingNamed(Spreadsheet, "sheetData").Exists) {
                Report("sheet-data", partName, "/worksheet", "A worksheet must contain one sheetData element.");
                if (data.IsNone) return;
            }
            int previousRow = 0;
            foreach (OfficeXmlNode row in data.Children(Spreadsheet, "row")) {
                _cancellationToken.ThrowIfCancellationRequested();
                if (Full) return;
                string? statedRow = row.Attribute("r");
                if (statedRow != null && (!TryReadUnsigned(statedRow, out uint index) || index == 0 || index > ExcelA1.MaxRows)) {
                    Report("row-index", partName, "/worksheet/sheetData/row", $"Row index '{statedRow}' is outside the worksheet.");
                    continue;
                }
                int priorRow = previousRow;
                int rowIndex = ExcelWorksheetCoordinates.GetRowIndex(row, ref previousRow);
                if ((!_validateDocumentMarkup && rowIndex <= priorRow) || rowIndex > ExcelA1.MaxRows) {
                    Report("row-index", partName, "/worksheet/sheetData/row", $"Row index '{rowIndex}' is repeated or out of order.");
                    continue;
                }
                int nextColumn = 1;
                foreach (OfficeXmlNode cell in row.Children(Spreadsheet, "c")) {
                    _cancellationToken.ThrowIfCancellationRequested();
                    if (Full) return;
                    ValidateCell(cell, partName, rowIndex, ref nextColumn, styleCount, sharedStringCount);
                }
            }
        }

        private static readonly string[] CellMetadataAttributes = { "cm", "vm" };

        private void ValidateCell(OfficeXmlNode cell, string partName, int row, ref int nextColumn, int styleCount, int? sharedStringCount) {
            string? reference = cell.Attribute("r");
            if (reference != null && (!ExcelA1.TryParseCellReferenceFast(reference.AsSpan(), out int statedRow, out int statedColumn)
                || statedRow != row || statedColumn < 1 || statedColumn > ExcelA1.MaxColumns)) {
                Report("cell-reference", partName, "/worksheet/sheetData/row/c", $"Cell reference '{reference}' is invalid for this row.");
                return;
            }
            int expectedColumn = nextColumn;
            int column = ExcelWorksheetCoordinates.GetColumnIndex(reference, ref nextColumn);
            string? path = reference;
            void AddIssue(string code, string message) {
                path ??= row >= 1 && row <= ExcelA1.MaxRows && column >= 1 && column <= ExcelA1.MaxColumns
                    ? ExcelA1.CellReference(row, column) : "/worksheet/sheetData/row/c";
                Report(code, partName, path, message);
            }

            // The public document check accepts coordinate order that the save preflight rejects.
            if (!_validateDocumentMarkup && column < expectedColumn) AddIssue("cell-reference", "The cell coordinate is repeated or out of order.");
            if (column > ExcelA1.MaxColumns) AddIssue("cell-reference", "The cell lies beyond the worksheet's column limit.");
            if (cell.Attribute("s") is string style && (!TryReadUnsigned(style, out uint styleIndex) || styleIndex != 0 && styleIndex >= styleCount)) {
                AddIssue("cell-style", $"Cell style index in attribute 's' ('{style}') does not refer to a cell format.");
            }

            foreach (string metadataAttribute in CellMetadataAttributes) {
                if (cell.Attribute(metadataAttribute) is string metadata && !TryReadUnsigned(metadata, out _)) {
                    AddIssue("cell-metadata", $"Cell metadata index in attribute '{metadataAttribute}' ('{metadata}') is not an unsigned integer.");
                }
            }
            if (cell.Attribute("ph") is string phonetic && phonetic is not ("0" or "1" or "true" or "false")) {
                AddIssue("cell-phonetic", $"Cell attribute 'ph' ('{phonetic}') is not a Boolean.");
            }

            int priorRank = -1;
            foreach (OfficeXmlNode child in cell.Children()) {
                if (child.NamespaceId != Spreadsheet) continue;
                int rank = child.LocalName switch { "f" => 0, "v" => 1, "is" => 2, "extLst" => 3, _ => -1 };
                if (rank <= priorRank) {
                    AddIssue("cell-content", $"The cell has an unexpected or out-of-order '{child.LocalName}' child.");
                    break;
                }
                priorRank = rank;
            }

            string? value = cell.ChildText(Spreadsheet, "v");
            switch (cell.Attribute("t")) {
                case "b" when value is not (null or "" or "0" or "1" or "true" or "false"):
                    AddIssue("cell-boolean", $"Cell value '{value}' is not a SpreadsheetML Boolean.");
                    break;
                case "s" when !string.IsNullOrEmpty(value) &&
                    (!TryReadUnsigned(value, out uint sharedIndex) || sharedStringCount == null || sharedIndex >= sharedStringCount.Value):
                    AddIssue("cell-shared-string", $"Shared string index '{value}' does not refer to a stored string.");
                    break;
                case null or "n" or "b" or "s" or "str" or "inlineStr" or "e" or "d":
                    break;
                default:
                    AddIssue("cell-type", $"Cell type '{cell.Attribute("t")}' is invalid.");
                    break;
            }
        }
    }
}
