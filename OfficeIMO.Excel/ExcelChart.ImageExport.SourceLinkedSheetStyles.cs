using System.Globalization;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel;

public sealed partial class ExcelChart {
    private sealed class SourceLinkedSheetStyles {
        internal readonly Dictionary<string, uint?> Cells = new(StringComparer.OrdinalIgnoreCase);
        internal readonly Dictionary<int, uint> Rows = new();
        internal readonly Dictionary<int, uint> Columns = new();
        internal uint Resolve(int row, int column, string reference) =>
            Cells.TryGetValue(reference, out uint? cellStyle) && cellStyle.HasValue ? cellStyle.Value :
            Rows.TryGetValue(row, out uint rowStyle) ? rowStyle :
            Columns.TryGetValue(column, out uint columnStyle) ? columnStyle : 0;
    }

    private static SourceLinkedSheetStyles? ReadSourceLinkedSheetStyles(ExcelSheet sheet, ref int remainingRecords) {
        int budget = remainingRecords;
        SourceLinkedSheetStyles? styles = sheet.ReadWorksheetObject(worksheet => ReadSourceLinkedSheetStyles(worksheet, ref budget), includePendingCells: true);
        remainingRecords = budget;
        return styles;
    }

    private static SourceLinkedSheetStyles? ReadSourceLinkedSheetStyles(OfficeXmlNode worksheet, ref int remainingRecords) {
        const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
        var result = new SourceLinkedSheetStyles();
        foreach (OfficeXmlNode columns in worksheet.Children(spreadsheet, "cols")) {
            if (--remainingRecords < 0) return null;
            foreach (OfficeXmlNode column in columns.Children(spreadsheet, "col")) {
                if (--remainingRecords < 0) return null;
                string? styleText = column.Attribute("style");
                if (styleText == null) continue;
                if (!TryStyleIndex(styleText, out uint style) ||
                    !TryStyleIndex(column.Attribute("min"), out uint first) ||
                    !TryStyleIndex(column.Attribute("max"), out uint last) ||
                    first == 0 || first > last || last > 16384 || last - first + 1 > remainingRecords) return null;
                remainingRecords -= (int)(last - first + 1);
                for (uint index = first; index <= last; index++) {
                    if (result.Columns.ContainsKey((int)index)) return null;
                    result.Columns.Add((int)index, style);
                }
            }
        }
        OfficeXmlNode data = worksheet.Child(spreadsheet, "sheetData");
        if (data.IsNone) return null;
        int previousRow = 0;
        foreach (OfficeXmlNode row in data.Children(spreadsheet, "row")) {
            if (--remainingRecords < 0) return null;
            int rowIndex;
            string? rowReference = row.Attribute("r");
            string? styleText = row.Attribute("s");
            string? customFormat = row.Attribute("customFormat");
            if (rowReference != null) {
                if (!TryStyleIndex(rowReference, out uint declaredRow)) {
                    if (row.FirstChild.Exists || styleText != null || customFormat != null) return null;
                    continue;
                }
                if (declaredRow == 0 || declaredRow > 1048576) return null;
                rowIndex = (int)declaredRow;
            } else {
                if (previousRow >= 1048576) return null;
                rowIndex = previousRow + 1;
            }
            previousRow = rowIndex;
            if (customFormat != null && customFormat != "true" && customFormat != "1" && customFormat != "false" && customFormat != "0") return null;
            if (customFormat == "true" || customFormat == "1") {
                if (!TryStyleIndex(styleText, out uint rowStyle) ||
                    result.Rows.ContainsKey(rowIndex)) return null;
                result.Rows.Add(rowIndex, rowStyle);
            }
            int previousColumn = 0;
            foreach (OfficeXmlNode cell in row.Children(spreadsheet, "c")) {
                if (--remainingRecords < 0) return null;
                string? reference = cell.Attribute("r");
                if (reference == null) {
                    if (previousColumn >= 16384) return null;
                    previousColumn++;
                    reference = ExcelA1.ColumnIndexToLetters(previousColumn) + rowIndex.ToString(CultureInfo.InvariantCulture);
                } else {
                    if (!ExcelA1.TryParseCellReferenceFast(reference, out int cellRow, out int column) ||
                        cellRow != rowIndex || column < 1 || column > 16384) return null;
                    previousColumn = column;
                }
                uint? style = null;
                string? cellStyle = cell.Attribute("s");
                if (cellStyle != null) {
                    if (!TryStyleIndex(cellStyle, out uint explicitStyle)) return null;
                    style = explicitStyle;
                }
                if (result.Cells.ContainsKey(reference)) return null;
                result.Cells.Add(reference, style);
            }
        }
        return result;
    }

    private static bool TryStyleIndex(string? text, out uint style) =>
        uint.TryParse(text, NumberStyles.None, CultureInfo.InvariantCulture, out style);
}
