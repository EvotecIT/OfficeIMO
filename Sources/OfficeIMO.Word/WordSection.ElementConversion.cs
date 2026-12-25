using OfficeIMO.OpenXml.Internal;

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
        CancellationToken cancellationToken = default) {
        var elements = new List<WordElement>();
        foreach (OfficeXmlNode block in WordInlineCollections.FlattenBlocks(blocks, expandControls: false)) {
            cancellationToken.ThrowIfCancellationRequested();
            // The typed walk this replaces never matched blocks the package holds untyped.
            if (!block.IsModelElement()) continue;
            if (block.Is(SectionNamespace, "p")) {
                if (!IsPureSectionBreakParagraph(block)) {
                    elements.AddRange(document.ConvertParagraphNodeToWordParagraphs(block, cancellationToken));
                }
            } else if (block.Is(SectionNamespace, "tbl")) {
                elements.Add(new WordTable(document, block));
            } else if (WordConverterNodes.IsBlockContentControl(block)) {
                // Suppress conversion-time field updates; the returned model remains editable.
                elements.Add(ConvertStdBlockToWordElements(document, block));
            }
        }
        return elements.AsReadOnly();
    }
}
