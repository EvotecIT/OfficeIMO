using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using static OfficeIMO.Word.OpenXml.WordXml;

namespace OfficeIMO.Word {
    /// <summary>Resolves logical table-cell spans from physical Open XML rows and cells.</summary>
    internal static class WordTableCellSpanResolver {
        internal static int GetColumnSpan(WordTableCell cell) => GetColumnSpan(cell.CellNode);

        internal static int GetColumnSpan(OfficeXmlNode cell) {
            int gridSpan = GetGridWidth(cell);
            if (gridSpan > 1) {
                return gridSpan;
            }

            if (cell.WChild("tcPr").WChild("hMerge").WVal() != "restart") {
                return 1;
            }
            int span = 1;
            OfficeXmlNode parentRow = cell.Parent.AncestorOrSelf(W, "tr");
            if (parentRow.IsNone) return span;
            bool foundAnchor = false;
            foreach (OfficeXmlNode continuation in WordTableXml.Cells(parentRow)) {
                if (!foundAnchor) {
                    foundAnchor = continuation == cell;
                    continue;
                }
                OfficeXmlNode merge = continuation.WChild("tcPr").WChild("hMerge");
                if (merge.IsNone || merge.WVal() == "restart") {
                    break;
                }
                span += GetGridWidth(continuation);
            }

            return span;
        }

        internal static int GetRowSpan(WordTableCell cell) {
            if (cell.VerticalMerge != WordCellMerge.Restart) {
                return 1;
            }

            IReadOnlyList<WordTableRow> rows = cell.ParentTable.Rows;
            int rowIndex = -1;
            for (int i = 0; i < rows.Count; i++) {
                if (rows[i].RowNode == cell.Parent.RowNode) {
                    rowIndex = i;
                    break;
                }
            }
            if (rowIndex < 0 || !TryGetLogicalColumn(cell.CellNode, out int logicalColumn)) {
                return 1;
            }

            int logicalWidth = GetColumnSpan(cell);
            int span = 1;
            for (int index = rowIndex + 1; index < rows.Count; index++) {
                WordTableCell? continuation = FindCellStartingAtLogicalColumn(rows[index], logicalColumn);
                if (continuation?.VerticalMerge != WordCellMerge.Continue
                    || GetColumnSpan(continuation) != logicalWidth) {
                    break;
                }

                span++;
            }

            return span;
        }

        internal static bool TryGetLogicalColumn(OfficeXmlNode target, out int logicalColumn) {
            OfficeXmlNode row = target.Parent.AncestorOrSelf(W, "tr");
            logicalColumn = Math.Max(0, WordTableXml.GridBefore(row));
            if (row.IsNone) return false;
            foreach (OfficeXmlNode cell in WordTableXml.Cells(row)) {
                if (cell == target) {
                    return true;
                }

                logicalColumn += GetGridWidth(cell);
            }

            return false;
        }

        private static WordTableCell? FindCellStartingAtLogicalColumn(WordTableRow row, int logicalColumn) {
            int currentColumn = GetGridBefore(row);
            foreach (WordTableCell cell in row.Cells) {
                if (currentColumn == logicalColumn) {
                    return cell;
                }

                if (currentColumn > logicalColumn) {
                    return null;
                }

                currentColumn += GetGridWidth(cell);
            }

            return null;
        }

        private static int GetGridBefore(WordTableRow row) => Math.Max(0, WordTableXml.GridBefore(row.RowNode));

        private static int GetGridWidth(WordTableCell cell) => GetGridWidth(cell.CellNode);

        private static int GetGridWidth(OfficeXmlNode cell) => WordTableXml.GridSpan(cell);
    }
}
