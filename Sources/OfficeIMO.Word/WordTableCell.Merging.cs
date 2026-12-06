using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using static OfficeIMO.Word.OpenXml.WordXml;

namespace OfficeIMO.Word;

public partial class WordTableCell {
    /// <summary>Merges this cell with the specified number of following logical cells.</summary>
    /// <param name="cellsCount">Number of additional cells to merge after this cell.</param>
    /// <param name="copyParagraphs">Moves merged cells' paragraphs into this cell when true; otherwise clears them.</param>
    public void MergeHorizontally(int cellsCount, bool copyParagraphs = false) {
        OfficeXmlNode[] targets = WordTableXml.CellsAfter(this.Node(), cellsCount).ToArray();
        HorizontalMerge = WordCellMerge.Restart;
        foreach (OfficeXmlNode next in targets) {
            MergeParagraphs(next, copyParagraphs);
            SetMergeContinuation(next, "hMerge");
        }
    }

    /// <summary>Removes horizontal merge declarations from this cell and the specified following logical cells.</summary>
    /// <param name="cellsCount">Number of additional cells to split after this cell.</param>
    public void SplitHorizontally(int cellsCount) {
        OfficeXmlNode[] targets = WordTableXml.CellsAfter(this.Node(), cellsCount).ToArray();
        HorizontalMerge = null;
        foreach (OfficeXmlNode next in targets)
            WordXmlEdits.RemoveChild(next.GetOrPrependChild(W, "tcPr"), "hMerge");
    }

    /// <summary>Merges this cell with cells at the same logical index in the specified following rows.</summary>
    /// <param name="cellsCount">Number of additional rows to merge below this cell.</param>
    /// <param name="copyParagraphs">Moves merged cells' paragraphs into this cell when true; otherwise clears them.</param>
    public void MergeVertically(int cellsCount, bool copyParagraphs = false) {
        OfficeXmlNode[] targets = WordTableXml.CellsBelow(this.Node(), cellsCount).ToArray();
        VerticalMerge = WordCellMerge.Restart;
        foreach (OfficeXmlNode next in targets) {
            MergeParagraphs(next, copyParagraphs);
            SetMergeContinuation(next, "vMerge");
        }
    }

    /// <summary>Removes vertical merge declarations from this cell and cells at the same logical index below it.</summary>
    /// <param name="cellsCount">Number of additional rows to split below this cell.</param>
    public void SplitVertically(int cellsCount) {
        OfficeXmlNode[] targets = WordTableXml.CellsBelow(this.Node(), cellsCount).ToArray();
        VerticalMerge = null;
        foreach (OfficeXmlNode next in targets)
            WordXmlEdits.RemoveChild(next.GetOrPrependChild(W, "tcPr"), "vMerge");
    }

    private static void SetMergeContinuation(OfficeXmlNode cell, string name) {
        OfficeXmlNode properties = cell.GetOrPrependChild(W, "tcPr");
        WordXmlEdits.ReplaceChild(properties, name, WTcPrView.Order, "continue");
        WordTableCellPropertiesNormalizer.Normalize(properties);
    }

    private void MergeParagraphs(OfficeXmlNode source, bool copyParagraphs) {
        OfficeXmlNode destination = this.Node();
        foreach (OfficeXmlNode paragraph in source.WElements("p").ToArray()) {
            paragraph.Remove();
            if (copyParagraphs) {
                OfficeXmlNode last = destination.LastChild;
                destination.InsertBefore(paragraph, last.LocalName == "extLst" ? last : default);
            }
        }
        WordTableXml.AppendContent(source, "p");
    }
}
