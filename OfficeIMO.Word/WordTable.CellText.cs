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
    public WordTable SetCellText(int rowIndex, int columnIndex, string? text, bool bold = false) {
        ArgumentOutOfRangeException.ThrowIfNegative(columnIndex);
        OfficeXmlNode row = GetIndexedRowNode(rowIndex);
        OfficeXmlNode cell = WordTableXml.Cells(row).ElementAtOrDefault(columnIndex);
        if (cell.IsNone) throw new ArgumentOutOfRangeException(nameof(columnIndex));

        OfficeXmlNode paragraph = cell.WChild("p");
        if (paragraph.IsNone) paragraph = WordTableXml.AppendContent(cell, "p");

        OfficeXmlNode first = paragraph.FirstChild;
        OfficeXmlNode run = first.NextSibling;
        // Generated cells already have an empty run. A populated run still takes the replacement path.
        if (!first.Is(W, "pPr") || !run.Is(W, "r") || run.FirstChild.Exists || run.NextSibling.Exists) {
            for (OfficeXmlNode child = first; child.Exists;) {
                OfficeXmlNode next = child.NextSibling;
                if (!child.Is(W, "pPr") && !child.IsExtensionMarkup()) child.Remove();
                child = next;
            }
            run = WordTableXml.AppendContent(paragraph, "r");
        }
        if (bold) WordTableXml.AppendContent(WordTableXml.AppendContent(run, "rPr"), "b");
        OfficeXmlNode runText = WordTableXml.AppendContent(run, "t");
        runText.SetAttribute(OfficeXmlNamespaces.Xml, "space", "preserve");
        runText.SetInnerText(text ?? string.Empty);
        return this;
    }
}
