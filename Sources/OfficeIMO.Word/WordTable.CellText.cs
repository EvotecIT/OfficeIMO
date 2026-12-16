using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.Word.OpenXml.WordXml;

namespace OfficeIMO.Word;

public partial class WordTable {
    /// <summary>
    /// Replaces the content of the first paragraph in an indexed cell with a single text run.
    /// This is the allocation-efficient path for filling rectangular reports; use
    /// <see cref="WordTableRow.Cells"/> when richer cell content is required.
    /// </summary>
    /// <param name="rowIndex">Zero-based row index.</param>
    /// <param name="columnIndex">Zero-based cell index within the row.</param>
    /// <param name="text">Text to place in the cell.</param>
    /// <param name="bold">Whether the new run is bold.</param>
    /// <returns>The current table for fluent use.</returns>
    internal WordTable SetCellText(int rowIndex, int columnIndex, string? text, bool bold = false) {
        ArgumentOutOfRangeException.ThrowIfNegative(columnIndex);
        ArgumentOutOfRangeException.ThrowIfNegative(rowIndex);
        OfficeXmlNode table = TableNode;
        OfficeXmlNode[] rows = GetRowIndex(table);
        if (rowIndex >= rows.Length) throw new ArgumentOutOfRangeException(nameof(rowIndex));
        OfficeXmlNode row = rows[rowIndex];
        OfficeXmlNode cell = WordTableXml.CellAtIndex(row, columnIndex);
        if (cell.IsNone) throw new ArgumentOutOfRangeException(nameof(columnIndex));

        OfficeXmlNode paragraph = cell.WChild("p");
        if (paragraph.Exists && !paragraph.IsModelElement()) paragraph = paragraph.NextModelSibling("p");
        if (paragraph.IsNone) paragraph = WordTableXml.AppendContent(cell, "p");

        OfficeXmlNode first = paragraph.FirstChild;
        OfficeXmlNode run = first.NextSibling;
        // Generated cells already have an empty run. A populated run still takes the replacement path.
        if (!first.Is(W, "pPr") || !run.Is(W, "r") || run.FirstChild.Exists || run.NextSibling.Exists) {
            WordTemplateStories.ClearSelectedChildren(paragraph, keep: "pPr");
            run = WordTableXml.AppendContent(paragraph, "r");
        }
        if (bold) WordTableXml.AppendContent(WordTableXml.AppendContent(run, "rPr"), "b");
        OfficeXmlNode runText = WordTableXml.AppendContent(run, "t");
        runText.SetAttribute(OfficeXmlNamespaces.Xml, "space", "preserve");
        runText.SetInnerText(text ?? string.Empty);
        // The edit stays inside one cell, so the table's rows are unchanged and the index stays valid.
        _rowIndexVersion = table.Tree!.Version;
        return this;
    }

    private OfficeXmlNode[]? _rowIndex;
    private OfficeXmlNode _rowIndexTable;
    private int _rowIndexVersion;

    /// <summary>
    /// Filling a report cell by cell would otherwise walk the table's rows on every call. The index is rebuilt after
    /// any edit made outside <see cref="SetCellText"/>, because the tree's version then no longer matches.
    /// </summary>
    private OfficeXmlNode[] GetRowIndex(OfficeXmlNode table) {
        if (_rowIndex != null && _rowIndexTable == table && table.Tree!.Version == _rowIndexVersion) return _rowIndex;
        _rowIndex = WordTableXml.Rows(table).ToArray();
        _rowIndexTable = table;
        _rowIndexVersion = table.Tree!.Version;
        return _rowIndex;
    }
}
