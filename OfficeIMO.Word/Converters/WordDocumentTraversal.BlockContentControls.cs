using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word;

internal static partial class WordDocumentTraversal {
    private const int MaximumBlockContentControlDepth = 128;

    internal static List<WordElement> ProjectStoryElements(WordDocument document, OfficeXmlNode content,
        Func<OfficeXmlNode, bool>? includeParagraph = null, CancellationToken cancellationToken = default) {
        var elements = new List<WordElement>();
        foreach (OfficeXmlNode child in content.SelectedChildren()) {
            cancellationToken.ThrowIfCancellationRequested();
            if (child.NamespaceId != WordXml.W) continue;
            switch (child.LocalName) {
                case "p" when includeParagraph == null || includeParagraph(child):
                    elements.AddRange(child.Tree == null
                        ? document.ConvertParagraphNodeToWordParagraphs(child)
                        : WordOwnedParagraphs.ProjectParagraph(document, child));
                    break;
                case "sdt":
                    elements.Add(child.SdkElement is SdtBlock block
                        ? WordSection.ConvertStdBlockToWordElements(document, block)
                        : new WordStructuredDocumentTag(document, child, isBlock: true));
                    break;
                case "tbl" when child.SdkElement is Table table:
                    elements.Add(new WordTable(document, table, initializeChildren: false, readOnly: true));
                    break;
                case "altChunk" when child.SdkElement is AltChunk chunk:
                    elements.Add(new WordEmbeddedDocument(document, chunk));
                    break;
            }
        }
        return elements;
    }

    /// <summary>Projects the immediate cached children of a Word block content control.</summary>
    internal static IReadOnlyList<WordElement> GetBlockContentElements(WordDocument document, SdtBlock? block,
        Func<Paragraph, bool>? includeParagraph = null, CancellationToken cancellationToken = default) {
        var elements = new List<WordElement>();
        if (block?.SdtContentBlock is not { } content) {
            return elements;
        }

        foreach (OpenXmlElement child in content.ChildElements) {
            cancellationToken.ThrowIfCancellationRequested();
            if (child is Paragraph paragraph && (includeParagraph == null || includeParagraph(paragraph))) {
                elements.AddRange(WordSection.ConvertParagraphToWordParagraphs(document, paragraph, cancellationToken: cancellationToken));
            } else if (child is Table table) {
                elements.Add(new WordTable(document, table, initializeChildren: false, readOnly: true));
            } else if (child is SdtBlock nested) {
                elements.Add(WordSection.ConvertStdBlockToWordElements(document, nested));
            }
        }

        return elements;
    }

    /// <summary>Expands ordinary block controls in place for formats with only static block content.</summary>
    internal static List<WordElement> ExpandBlockContentControls(List<WordElement> elements, CancellationToken cancellationToken) {
        if (!elements.Any(element => element is WordStructuredDocumentTag { BlockNode.IsNone: false })) {
            return elements;
        }

        var projected = new List<WordElement>(elements.Count);
        Append(elements, depth: 0);
        return projected;

        void Append(IReadOnlyList<WordElement> source, int depth) {
            foreach (WordElement element in source) {
                cancellationToken.ThrowIfCancellationRequested();
                (WordDocument Document, SdtBlock Block)? blockContent = element switch {
                    WordStructuredDocumentTag control when control.BlockNode.SdkElement is SdtBlock block => (control.Document, block),
                    WordCoverPage coverPage when depth > 0 => (coverPage.Document, coverPage.SdtBlock),
                    _ => null
                };
                if (blockContent is not { } content) {
                    projected.Add(element);
                    continue;
                }

                if (depth >= MaximumBlockContentControlDepth) {
                    throw new InvalidDataException(
                        $"Structured document tag nesting exceeds the supported limit of {MaximumBlockContentControlDepth} levels.");
                }

                Append(GetBlockContentElements(content.Document, content.Block, cancellationToken: cancellationToken), depth + 1);
            }
        }
    }
}
