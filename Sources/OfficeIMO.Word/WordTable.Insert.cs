using System.Globalization;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using static OfficeIMO.Word.OpenXml.WordXml;

namespace OfficeIMO.Word;

public partial class WordTable {
    /// <summary>
    /// Inserts a row at a zero-based logical index, including rows inside content controls and custom XML.
    /// The row spans the table's grid columns; inside a vertical merge it joins the merged cell, and that column's
    /// value is added to the merged cell.
    /// </summary>
    private WordTableRow InsertRow(int index, IReadOnlyList<object?> values) {
        ArgumentNullException.ThrowIfNull(values);
        OfficeXmlNode table = this.Node();
        var existing = WordTableXml.Rows(table).ToList();
        ArgumentOutOfRangeException.ThrowIfNegative(index);
        ArgumentOutOfRangeException.ThrowIfGreaterThan(index, existing.Count);
        int columns = existing.Count > 0 ? WordTableXml.GridColumnCount(existing[0]) : values.Count;
        if (values.Count > columns) throw new ArgumentException("The inserted row has more values than the table has columns.", nameof(values));

        WordTableRow row = AddRowWithCells(columns);
        OfficeXmlNode rowNode = row.Node();
        if (index < existing.Count) {
            rowNode.Remove();
            OfficeXmlNode anchor = WordTableXml.InsertionAnchor(table, existing[index], before: true);
            anchor.Parent.InsertBefore(rowNode, anchor);
            ContinueVerticalMerges(rowNode, existing[index]);
        }
        for (int column = 0; column < values.Count; column++) {
            string text = OfficeIMO.OfficeRoundTripNumberText.FormatObject(values[column], CultureInfo.CurrentCulture) ?? string.Empty;
            OfficeXmlNode merged = index < existing.Count ? FindVerticalMergeStart(existing, index, column) : default;
            if (merged.Exists) GetCell(merged).AddParagraph(text);
            else GetCell(WordTableXml.CellAtColumn(rowNode, column)!.Value.Cell).AddParagraph(text, true);
        }
        return row;
    }

    /// <summary>
    /// Inserts a column at a zero-based grid column and returns its cells in row order. Inside a merged or spanned
    /// cell the column widens that cell, which is the cell returned for the row and receives its value.
    /// </summary>
    private IReadOnlyList<WordTableCell> InsertColumn(int index, IReadOnlyList<object?> values) {
        ArgumentNullException.ThrowIfNull(values);
        var rows = Rows;
        if (index < 0 || rows.Any(row => index > WordTableXml.GridColumnCount(row.Node()))) throw new ArgumentOutOfRangeException(nameof(index));
        if (values.Count > rows.Count) throw new ArgumentException("The inserted column has more values than the table has rows.", nameof(values));
        var added = new List<WordTableCell>(rows.Count);
        for (int row = 0; row < rows.Count; row++) {
            WordTableCell cell = InsertColumnCell(rows[row], index, out bool merged);
            if (row < values.Count) cell.AddParagraph(OfficeIMO.OfficeRoundTripNumberText.FormatObject(values[row], CultureInfo.CurrentCulture) ?? string.Empty, !merged);
            added.Add(cell);
        }
        RefreshGrid();
        return added;
    }

    private static WordTableCell InsertColumnCell(WordTableRow row, int column, out bool merged) {
        OfficeXmlNode rowNode = row.Node();
        var covering = WordTableXml.CellAtColumn(rowNode, column);
        merged = false;
        if (covering is { } existing && existing.Column < column) {
            SetGridSpan(existing.Cell, WordTableXml.GridSpan(existing.Cell) + 1);
            merged = true;
            return FindCellView(row, existing.Cell);
        }

        OfficeXmlNode target = covering?.Cell ?? default;
        OfficeXmlNode parent = target.Exists ? target.Parent : rowNode;
        OfficeXmlNode cell = parent.InsertBefore(parent.CreateElement(W, "tc"), target.Exists ? target : WordTableXml.TerminalExtension(parent));
        OfficeXmlNode width = WordTableXml.AppendContent(WordTableXml.AppendContent(cell, "tcPr"), "tcW");
        width.SetAttribute(W, "type", "dxa");
        width.SetAttribute(W, "w", "2400");
        WordTableXml.AppendContent(cell, "p");

        if (!WordTableXml.ContinuesMerge(target, "hMerge")) return FindCellView(row, cell);

        SetCellMerge(cell, "hMerge", "continue");
        merged = true;
        OfficeXmlNode anchor = target;
        while (WordTableXml.ContinuesMerge(anchor, "hMerge") && PreviousDirectCell(anchor) is { Exists: true } previous) anchor = previous;
        return FindCellView(row, anchor);
    }

    private static OfficeXmlNode PreviousDirectCell(OfficeXmlNode cell) {
        for (OfficeXmlNode node = cell.PreviousSibling; node.Exists; node = node.PreviousSibling) {
            if (node.Is(W, "tc")) return node;
        }
        return default;
    }

    private WordTableCell GetCell(OfficeXmlNode cell) {
        OfficeXmlNode row = cell.Parent.AncestorOrSelf(W, "tr");
        return FindCellView(Rows.First(candidate => candidate.Node() == row), cell);
    }

    private static WordTableCell FindCellView(WordTableRow row, OfficeXmlNode cell) =>
        row.Cells.First(candidate => candidate.Node() == cell);

    private static void ContinueVerticalMerges(OfficeXmlNode row, OfficeXmlNode next) {
        OfficeXmlNode[] cells = WordTableXml.Cells(row).ToArray();
        for (int column = Math.Max(0, WordTableXml.GridBefore(next)); column < cells.Length;) {
            if (WordTableXml.CellAtColumn(next, column) is not { } covering) break;
            OfficeXmlNode below = covering.Cell;
            int span = WordTableXml.GridSpan(below), covered = covering.Column + span - column;
            if (WordTableXml.ContinuesMerge(below, "vMerge")) {
                SetCellMerge(cells[column], "vMerge", "continue");
                OfficeXmlNode horizontal = below.WChild("tcPr").WChild("hMerge");
                if (horizontal.Exists) {
                    OfficeXmlNode properties = cells[column].WChild("tcPr");
                    properties.InsertOrdered(horizontal.Clone(), WTcPrView.Order);
                }
                if (span > 1) {
                    SetGridSpan(cells[column], span);
                    for (int extra = column + 1; extra < column + covered && extra < cells.Length; extra++) cells[extra].Remove();
                }
            }
            column += covered;
        }
    }

    private static void SetGridSpan(OfficeXmlNode cell, int span) =>
        WordXmlEdits.ReplaceChild(cell.GetOrPrependChild(W, "tcPr"), "gridSpan", WTcPrView.Order, span.ToString(CultureInfo.InvariantCulture));

    private static void SetCellMerge(OfficeXmlNode cell, string name, string token) =>
        cell.GetOrPrependChild(W, "tcPr").GetOrAddChild(W, name, WTcPrView.Order).SetAttribute(W, "val", token);

    private static OfficeXmlNode FindVerticalMergeStart(IReadOnlyList<OfficeXmlNode> rows, int index, int column) {
        if (!WordTableXml.ContinuesMerge(WordTableXml.CellAtColumn(rows[index], column)?.Cell ?? default, "vMerge")) return default;
        for (int row = index - 1; row >= 0; row--) {
            OfficeXmlNode cell = WordTableXml.CellAtColumn(rows[row], column)?.Cell ?? default;
            if (!WordTableXml.ContinuesMerge(cell, "vMerge")) return cell;
        }
        return default;
    }

    /// <summary>Hands a merged cell starting in a row about to be removed, with its content, to the next row.</summary>
    internal void ReleaseVerticalMerges(OfficeXmlNode row) {
        if (!WordTableXml.Cells(row).Any(cell => cell.WChild("tcPr").WChild("vMerge").Exists)) return;
        var rows = WordTableXml.Rows(TableNode).ToList();
        int index = rows.IndexOf(row);
        if (index < 0 || index + 1 >= rows.Count) return;
        int column = WordTableXml.GridBefore(row);
        foreach (OfficeXmlNode cell in WordTableXml.Cells(row)) {
            int span = WordTableXml.GridSpan(cell);
            OfficeXmlNode below = WordTableXml.CellAtColumn(rows[index + 1], column)?.Cell ?? default;
            if (cell.WChild("tcPr").WChild("vMerge").Exists && !WordTableXml.ContinuesMerge(cell, "vMerge")
                && WordTableXml.ContinuesMerge(below, "vMerge")) {
                foreach (OfficeXmlNode content in OpenXml.WordXml.Elements(below).Where(IsCellContent).ToArray()) content.Remove();
                // The anchor's comments and instructions move with its content: those before each element, and those
                // after the last one.
                OfficeXmlTree tree = below.Tree!;
                foreach (OfficeXmlNode content in OpenXml.WordXml.Elements(cell).Where(IsCellContent).ToArray()) {
                    tree.MoveWithLeadingMarkup(content.Node, below.Node);
                }
                tree.SetMarkupGap(below.Node, leading: false, tree.MarkupGap(cell.Node, leading: false));
                SetCellMerge(below, "vMerge", "restart");
            }
            column += span;
        }

        static bool IsCellContent(OfficeXmlNode element) => !element.Is(W, "tcPr");
    }
}
