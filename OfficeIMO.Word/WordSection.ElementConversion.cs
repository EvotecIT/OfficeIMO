using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.Word.OpenXml.WordXml;

namespace OfficeIMO.Word;

public partial class WordSection {
    /// <summary>
    /// Wraps existing blocks in source order without inserting content or initializing
    /// table children. Paragraphs use the same run-level projection as Elements;
    /// pure section boundaries are structural and have no returned Word element.
    /// </summary>
    internal static IReadOnlyList<WordElement> WrapBlockElements(
        WordDocument document,
        IEnumerable<OfficeXmlNode> blocks,
        CancellationToken cancellationToken = default) =>
        ProjectBlockElements(document, blocks, includeEmbeddedDocuments: false, cancellationToken: cancellationToken).AsReadOnly();

    internal static List<WordElement> ProjectBlockElements(WordDocument document, IEnumerable<OfficeXmlNode> blocks,
        bool includeEmbeddedDocuments = true, bool omitSectionBoundaries = true, CancellationToken cancellationToken = default) {
        var elements = new List<WordElement>();
        foreach (OfficeXmlNode block in blocks) {
            cancellationToken.ThrowIfCancellationRequested();
            if (block.NamespaceId != W || !block.IsModelElement()) continue;
            switch (block.LocalName) {
                case "p" when !omitSectionBoundaries || !IsPureSectionBreakParagraph(block):
                    elements.AddRange(document.ConvertParagraphNodeToWordParagraphs(block, cancellationToken));
                    break;
                case "tbl":
                    elements.Add(new WordTable(document, block));
                    break;
                case "sdt":
                    elements.Add(WrapBlockControl(document, block));
                    break;
                case "altChunk" when includeEmbeddedDocuments:
                    elements.Add(new WordEmbeddedDocument(document, block));
                    break;
            }
        }
        return elements;
    }

    internal static WordElement WrapBlockControl(WordDocument document, OfficeXmlNode block) {
        if (WordCoverPage.IsCoverPageControl(block)) return new WordCoverPage(document, block);
        if (WordTableOfContent.WrapGalleryControl(document, block) is { } toc) return toc;
        if (WordWatermark.IsWatermarkBlock(block)) return new WordWatermark(document, block);
        return new WordStructuredDocumentTag(document, block, isBlock: true);
    }
}
