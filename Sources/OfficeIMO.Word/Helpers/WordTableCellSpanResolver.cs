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

        /// <summary>
        /// Whether a cell continues a merged cell above it. Word starts a merge at a continuation without a merged cell
        /// of the same columns right above, and shows its content.
        /// </summary>
        internal static bool IsVerticalMergeContinuation(WordTableCell cell) {
            if (cell.VerticalMerge != WordCellMerge.Continue) return false;
            OfficeXmlNode row = cell.CellNode.Parent.AncestorOrSelf(W, "tr");
            OfficeXmlNode above = PreviousRow(row);
            if (above.IsNone || !TryGetLogicalColumn(cell.CellNode, out int column)) return false;
            int current = Math.Max(0, WordTableXml.GridBefore(above));
            foreach (OfficeXmlNode candidate in WordTableXml.Cells(above)) {
                if (current == column)
                    return candidate.WChild("tcPr").WChild("vMerge").Exists && GetColumnSpan(candidate) == GetColumnSpan(cell);
                if (current > column) return false;
                current += GetGridWidth(candidate);
            }
            return false;
        }

        private static OfficeXmlNode PreviousRow(OfficeXmlNode row) {
            // Content controls can hold single rows, so the search goes back from the row instead of through the table.
            for (OfficeXmlNode node = row; node.Exists && !node.Is(W, "tbl"); node = node.Parent) {
                for (OfficeXmlNode sibling = node.PreviousSibling; sibling.Exists; sibling = sibling.PreviousSibling) {
                    if (!sibling.IsModelElement()) continue;
                    if (sibling.Is(W, "tr")) return sibling;
                    OfficeXmlNode container = sibling.Is(W, "sdt") ? sibling.WChild("sdtContent") : sibling.Is(W, "customXml") ? sibling : default;
                    OfficeXmlNode last = container.IsNone ? default : WordTableXml.Rows(container).LastOrDefault();
                    if (last.Exists) return last;
                }
            }
            return default;
        }

        internal static int GetRowSpan(WordTableCell cell) {
            if (cell.VerticalMerge == null || IsVerticalMergeContinuation(cell)) {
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
