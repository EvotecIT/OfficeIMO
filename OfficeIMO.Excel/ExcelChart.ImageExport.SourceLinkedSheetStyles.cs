using System.Globalization;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel;

// Source-linked number formats use the numeric styles of the source worksheet's cells, rows and columns.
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
        SourceLinkedSheetStyles? result = sheet.ReadWorksheetObject(worksheet => {
            OfficeXmlNode data = worksheet.Child(Sml, "sheetData");
            return data.IsNone ? null : ReadSourceLinkedSheetStyles(worksheet, ReadSourceStyleRows(data), ref budget);
        }, includePendingCells: true, readGrid: grid => ReadSourceLinkedSheetStyles(grid.Metadata,
            grid.Rows.Select(row => (row.Markup, (ExcelGridRow?)row)), ref budget));
        remainingRecords = budget;
        return result;
    }

    private static IEnumerable<(OfficeXmlNode Markup, ExcelGridRow? Native)> ReadSourceStyleRows(OfficeXmlNode data) {
        foreach (OfficeXmlNode row in data.Children(Sml, "row")) yield return (row, null);
    }

    private static IEnumerable<(OfficeXmlNode Markup, int CompactsBefore)> ReadSourceStyleCells(OfficeXmlNode markup, ExcelGridRow? row) {
        if (row == null) {
            foreach (OfficeXmlNode cell in markup.Children(Sml, "c")) yield return (cell, 0);
        } else {
            foreach (ExcelGridCell cell in row.MarkupCells) yield return (cell.Markup, row.CompactsBefore(cell));
        }
    }

    private static SourceLinkedSheetStyles? ReadSourceLinkedSheetStyles(OfficeXmlNode worksheet,
        IEnumerable<(OfficeXmlNode Markup, ExcelGridRow? Native)> rows, ref int remainingRecords) {
        var result = new SourceLinkedSheetStyles();
        foreach (OfficeXmlNode columns in worksheet.Children(Sml, "cols")) {
            if (--remainingRecords < 0) return null;
            foreach (OfficeXmlNode column in columns.Children(Sml, "col")) {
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
        int previousRow = 0;
        foreach ((OfficeXmlNode markup, ExcelGridRow? row) in rows) {
            if (--remainingRecords < 0) return null;
            int rowIndex;
            string? referenceRow = markup.Attribute("r");
            if (referenceRow != null) {
                if (!TryStyleIndex(referenceRow, out uint declaredRow)) {
                    if (row is { CompactCount: > 0 } || markup.FirstChild.Exists || markup.HasAttribute("s") || markup.HasAttribute("customFormat")) return null;
                    continue;
                }
                if (declaredRow == 0 || declaredRow > 1048576) return null;
                rowIndex = (int)declaredRow;
            } else {
                if (previousRow >= 1048576) return null;
                rowIndex = previousRow + 1;
            }
            previousRow = rowIndex;
            string? customFormat = markup.Attribute("customFormat");
            if (customFormat != null && customFormat != "true" && customFormat != "1" && customFormat != "false" && customFormat != "0") return null;
            if (customFormat == "true" || customFormat == "1") {
                if (!TryStyleIndex(markup.Attribute("s"), out uint rowStyle) ||
                    result.Rows.ContainsKey(rowIndex)) return null;
                result.Rows.Add(rowIndex, rowStyle);
            }
            int previousColumn = 0;
            int nextCompact = 0;
            foreach ((OfficeXmlNode cell, int preceding) in ReadSourceStyleCells(markup, row)) {
                if (--remainingRecords < 0 || (row != null &&
                    !AddCompactStyles(row, preceding, rowIndex, result.Cells, ref nextCompact, ref previousColumn, ref remainingRecords))) return null;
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
                if (cell.Attribute("s") is string styleText) {
                    if (!TryStyleIndex(styleText, out uint explicitStyle)) return null;
                    style = explicitStyle;
                }
                if (result.Cells.ContainsKey(reference)) return null;
                result.Cells.Add(reference, style);
            }
            if (row != null && !AddCompactStyles(row, row.CompactCount, rowIndex, result.Cells, ref nextCompact, ref previousColumn, ref remainingRecords)) return null;
        }
        return result;
    }

    private static bool AddCompactStyles(ExcelGridRow row, int end, int rowIndex, Dictionary<string, uint?> styles,
        ref int next, ref int previousColumn, ref int remainingRecords) {
        while (next < end) {
            if (--remainingRecords < 0) return false;
            ref ExcelStoredCell cell = ref row.CompactCellAt(next++);
            previousColumn = cell.Column;
            string reference = ExcelA1.CellReference(rowIndex, cell.Column);
            if (styles.ContainsKey(reference)) return false;
            styles.Add(reference, cell.HasStyle ? cell.Style : null);
        }
        return true;
    }

    private static bool TryStyleIndex(string? text, out uint style) =>
        uint.TryParse(text, NumberStyles.None, CultureInfo.InvariantCulture, out style);
}
