using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        // A table over buffered cells stays buffered when the header row needs no rewriting and
        // the range is complete; other tables take the DOM route, which fills and renames cells.
        private bool TryGetPendingTableHeaders(string range, out IReadOnlyList<string>? headers) {
            headers = null;
            ExcelCellValueBuffer? buffer = _pendingCellValueDirectSaveBuffer;
            if (buffer == null
                || !CanAcceptPendingDirectCell()
                || !ExcelA1.TryParseStrictRange(range, out int firstRow, out int firstColumn, out int lastRow, out int lastColumn)
                || firstRow >= lastRow
                || firstColumn > lastColumn) {
                return false;
            }

            var names = new string[lastColumn - firstColumn + 1];
            var used = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            for (int column = firstColumn; column <= lastColumn; column++) {
                int cellIndex = buffer.FindCell(firstRow, column);
                if (cellIndex < 0
                    || buffer.GetCell(cellIndex) is not { Kind: ExcelBufferedCellKind.Text, Reference: string name }
                    || string.IsNullOrWhiteSpace(name)
                    || name.IndexOf('\n') >= 0
                    || name.IndexOf('\r') >= 0
                    || !used.Add(name)) {
                    return false;
                }

                names[column - firstColumn] = name;
            }

            for (int row = firstRow + 1; row <= lastRow; row++) {
                for (int column = firstColumn; column <= lastColumn; column++) {
                    if (!buffer.Contains(row, column)) {
                        return false;
                    }
                }
            }

            headers = names;
            return true;
        }

        // Returns null for cells that do not participate in numeric column detection.
        private bool? IsNumericTableCell(int row, int column) {
            ExcelCellValueBuffer? buffer = _pendingCellValueDirectSaveBuffer;
            if (buffer != null) {
                int cellIndex = buffer.FindCell(row, column);
                if (cellIndex < 0) return null;
                ExcelBufferedCell buffered = buffer.GetCell(cellIndex);
                switch (buffered.Kind) {
                    case ExcelBufferedCellKind.StyleOnly:
                        return null;
                    case ExcelBufferedCellKind.Text:
                    case ExcelBufferedCellKind.Blank:
                    case ExcelBufferedCellKind.Boolean:
                        return false;
                }

                if (buffered.Kind != ExcelBufferedCellKind.Formula) return true;
                uint style = GetEffectiveBufferedStyle(buffer, cellIndex);
                return style != 0U && GetCellStyleByIndex(style).NumberFormatId != 0U ? true : null;
            }

            var existing = TryGetExistingCell(row, column);
            if (existing == null) return null;
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            OfficeXmlNode cell = existing.Markup;
            string? type = cell.Attribute("t");
            bool numericType = type is null or "n" or "d";
            if (cell.Child(spreadsheet, "is").Exists) return false;
            if (cell.Child(spreadsheet, "v").Exists) return numericType;
            if (!numericType || !cell.Child(spreadsheet, "f").Exists) return null;
            uint styleIndex = cell.UInt32Attribute("s") ?? 0U;
            return styleIndex != 0U && GetCellStyleByIndex(styleIndex).NumberFormatId != 0U ? true : null;
        }

        private bool HasHorizontalAlignment(int row, int column) {
            ExcelCellValueBuffer? buffer = _pendingCellValueDirectSaveBuffer;
            int cellIndex = buffer?.FindCell(row, column) ?? -1;
            if (cellIndex < 0) {
                return !string.IsNullOrWhiteSpace(GetCellStyle(row, column).HorizontalAlignmentToken);
            }

            uint style = buffer!.GetStyle(cellIndex);
            if (style == 0U) return false;
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            OfficeXmlNode styles = ExcelDocument.ReadWorkbookStyles(ExcelPartRef.Workbook(_excelDocument));
            foreach (OfficeXmlNode format in styles.Child(spreadsheet, "cellXfs").Children(spreadsheet, "xf")) {
                if (style-- == 0U) return format.Child(spreadsheet, "alignment").Attribute("horizontal") != null;
            }
            return false;
        }
    }
}
