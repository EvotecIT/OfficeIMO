using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.Word.OpenXml.WordXml;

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
                    elements.Add(child.SdkElement is DocumentFormat.OpenXml.Wordprocessing.SdtBlock block
                        ? WordSection.ConvertStdBlockToWordElements(document, block)
                        : new WordStructuredDocumentTag(document, child, isBlock: true));
                    break;
                case "tbl":
                    elements.Add(document.ReadOnlyTableView(child));
                    break;
                case "altChunk" when child.SdkElement is DocumentFormat.OpenXml.Wordprocessing.AltChunk chunk:
                    elements.Add(new WordEmbeddedDocument(document, chunk));
                    break;
            }
        }
        return elements;
    }

    /// <summary>Projects the immediate cached children of a Word block content control.</summary>
    internal static IReadOnlyList<WordElement> GetBlockContentElements(WordDocument document, OfficeXmlNode block,
        Func<OfficeXmlNode, bool>? includeParagraph = null, CancellationToken cancellationToken = default) {
        var elements = new List<WordElement>();
        Append(block.WChild("sdtContent"), 0);
        return elements;

        void Append(OfficeXmlNode content, int depth) {
            if (depth >= MaximumBlockContentControlDepth) {
                throw new InvalidDataException(
                    $"Structured document tag nesting exceeds the supported limit of {MaximumBlockContentControlDepth} levels.");
            }
            foreach (OfficeXmlNode child in content.Children()) {
                cancellationToken.ThrowIfCancellationRequested();
                if (child.Is(W, "p") && (includeParagraph == null || includeParagraph(child))) {
                    elements.AddRange(document.ConvertParagraphNodeToWordParagraphs(child, cancellationToken));
                } else if (child.Is(W, "tbl")) {
                    elements.Add(document.ReadOnlyTableView(child));
                } else if (child.Is(W, "sdt")) {
                    elements.AddRange(WordConverterNodes.WrapBlockElements(document, new[] { child }, cancellationToken));
                } else if (child.Is(Mc, "AlternateContent")) {
                    Append(WordAlternateContentResolver.SelectBranch(child), depth + 1);
                }
            }
        }
    }

    /// <summary>Expands ordinary block controls in place for formats with only static block content.</summary>
    internal static List<WordElement> ExpandBlockContentControls(List<WordElement> elements, CancellationToken cancellationToken) {
        if (!elements.Any(element => element is WordStructuredDocumentTag control && control.SdtBlockNode().Exists)) return elements;

        var projected = new List<WordElement>(elements.Count);
        Append(elements, depth: 0);
        return projected;

        void Append(IReadOnlyList<WordElement> source, int depth) {
            foreach (WordElement element in source) {
                cancellationToken.ThrowIfCancellationRequested();
                (WordDocument Document, OfficeXmlNode Block)? blockContent = element switch {
                    WordStructuredDocumentTag control => (control.Document, control.SdtBlockNode()),
                    WordCoverPage coverPage when depth > 0 => (coverPage.Document, coverPage.SdtBlockNode()),
                    _ => null
                };
                if (blockContent is not { Block.Exists: true } content) {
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
