using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.Word.OpenXml.WordXml;

namespace OfficeIMO.Word;

internal static partial class WordDocumentTraversal {
    private const int MaximumBlockContentControlDepth = 128;

    internal static List<WordElement> ProjectStoryElements(WordDocument document, OfficeXmlNode content,
        Func<OfficeXmlNode, bool>? includeParagraph = null, CancellationToken cancellationToken = default) {
        var elements = new List<WordElement>();
        foreach (OfficeXmlNode child in WordInlineCollections.FlattenBlocks(content.SelectedChildren(), expandControls: false)) {
            cancellationToken.ThrowIfCancellationRequested();
            if (child.NamespaceId != W || !child.IsModelElement()) continue;
            switch (child.LocalName) {
                case "p" when includeParagraph == null || includeParagraph(child):
                    elements.AddRange(document.ConvertParagraphNodeToWordParagraphs(child, cancellationToken));
                    break;
                case "sdt":
                    elements.Add(ProjectBlockControl(document, child));
                    break;
                case "tbl":
                    elements.Add(document.ReadOnlyTableView(child));
                    break;
                case "altChunk":
                    elements.Add(new WordEmbeddedDocument(document, child));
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
            foreach (OfficeXmlNode child in WordInlineCollections.FlattenBlocks(content.Elements(), expandControls: false)) {
                cancellationToken.ThrowIfCancellationRequested();
                if (child.Is(Mc, "AlternateContent")) {
                    Append(WordAlternateContentResolver.SelectBranch(child), depth + 1);
                    continue;
                }
                if (!child.IsModelElement()) continue;
                if (child.Is(W, "p") && (includeParagraph == null || includeParagraph(child))) {
                    elements.AddRange(document.ConvertParagraphNodeToWordParagraphs(child, cancellationToken));
                } else if (child.Is(W, "tbl")) {
                    elements.Add(document.ReadOnlyTableView(child));
                } else if (child.Is(W, "sdt")) {
                    elements.Add(ProjectBlockControl(document, child));
                }
            }
        }
    }

    internal static WordElement ProjectBlockControl(WordDocument document, OfficeXmlNode block) {
        return WordWatermark.IsWatermarkBlock(block)
            ? new WordWatermark(document, block)
            : new WordStructuredDocumentTag(document, block, isBlock: true);
    }

    /// <summary>Expands ordinary block controls in place for formats with only static block content.</summary>
    /// <param name="elements">The blocks to project.</param>
    /// <param name="cancellationToken">Stops the walk.</param>
    /// <param name="includeGalleries">Also expands top-level cover pages and tables of contents, for formats that have no element of their own for them. An index and a list of captions are always expanded.</param>
    internal static IReadOnlyList<WordElement> ExpandBlockContentControls(IReadOnlyList<WordElement> elements, CancellationToken cancellationToken, bool includeGalleries = false) {
        if (!elements.Any(element => element is WordStructuredDocumentTag control && control.SdtBlockNode().Exists
            || includeGalleries && element is WordCoverPage or WordTableOfContents
            || element is WordTableOfContents { ListsOtherThanHeadings: true })) return elements;

        var projected = new List<WordElement>(elements.Count);
        Append(elements, depth: 0);
        return projected;

        void Append(IReadOnlyList<WordElement> source, int depth) {
            foreach (WordElement element in source) {
                cancellationToken.ThrowIfCancellationRequested();
                (WordDocument Document, OfficeXmlNode Block)? blockContent = element switch {
                    WordStructuredDocumentTag control => (control.Document, control.SdtBlockNode()),
                    WordCoverPage coverPage when includeGalleries || depth > 0 => (coverPage.Document, coverPage.SdtBlockNode()),
                    WordTableOfContents contents when includeGalleries || contents.ListsOtherThanHeadings => (contents.Document, contents.SdtBlockNode()),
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
