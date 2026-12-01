using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    // Contains public methods for editing paragraphs.
    public partial class WordParagraph {
        /// <summary>
        /// Add Break to the paragraph. By default it adds soft break (SHIFT+ENTER)
        /// </summary>
        /// <param name="breakType">Optional argument to add a specific type of break.</param>
        /// <returns>The new WordParagraph that this method creates.</returns>
        public WordParagraph AddBreak(WordBreakType? breakType = null) {
            string? token = breakType switch {
                null => null,
                WordBreakType.Page => "page",
                WordBreakType.Column => "column",
                WordBreakType.TextWrapping => "textWrapping",
                _ => throw new ArgumentOutOfRangeException(nameof(breakType))
            };
            return AppendInlineRun("br", token, inheritParent: true);
        }

        /// <summary>
        /// Remove the paragraph from WordDocument
        /// </summary>
        /// <exception cref="InvalidOperationException"></exception>
        public void Remove() {
            _list?.RemoveItem(this);
            OfficeXmlNode paragraph = ParagraphNode;
            if (paragraph.IsNone)
                throw new InvalidOperationException($"Cannot remove paragraph because it is not initialized in the document. Paragraph text: '{Text}'.");
            if (paragraph.Parent.IsNone)
                throw new InvalidOperationException($"Cannot remove paragraph because it no longer has a parent. Paragraph text: '{Text}'.");

            OfficeXmlNode control = InlineControl;
            if (!control.IsNone) {
                _document.RemoveContentWithOwnedParts(control);
                bool requiredCellParagraph = paragraph.Parent.Is(W, "tc") &&
                    (paragraph.PreviousSibling.Is(W, "tbl") || !paragraph.Parent.WElements("p").Any(child => child != paragraph));
                if (!requiredCellParagraph && paragraph.WChild("pPr").WChild("sectPr").IsNone &&
                    !paragraph.Elements().Any(child => !child.Is(W, "pPr"))) {
                    _document.RemoveContentWithOwnedParts(paragraph);
                }
                return;
            }
            OfficeXmlNode run = InlineRunNode;
            if (!run.IsNone && !run.Ancestor(W, "hyperlink").IsNone) {
                _document.RemoveContentWithOwnedParts(run);
                return;
            }

            bool owned = paragraph.Tree != null;
            if (!owned || _ownedBookmarkNode != NoNode) Bookmark?.Remove();
            Break?.Remove();
            if (ParagraphNode.Parent.IsNone) return;
            Equation?.Remove();
            if (Hyperlink != null) RemoveHyperLink();
            if (!owned || _ownedFieldProjection) {
                WordField? field = Field;
                if (field?.Field != null) field.Remove();
            }

            paragraph = ParagraphNode;
            if (paragraph.Parent.IsNone) return;
            OfficeXmlNode first = paragraph.WChild("r");
            bool multipleRuns = !first.IsNone && !first.NextSiblingNamed(W, "r").IsNone;
            OfficeXmlNode removal = multipleRuns ? InlineRunNode : paragraph;
            if (removal.IsNone) return;
            if (multipleRuns && removal.Parent != paragraph) {
                // The image can be in an insertion or another inline wrapper with its own sibling content.
                Image?.Remove();
                return;
            }
            _document.RemoveContentWithOwnedParts(removal);
        }

        /// <summary>
        /// Add paragraph right after existing paragraph.
        /// This can be useful to add empty lines, or moving cursor to next line
        /// </summary>
        /// <param name="wordParagraph">Optional WordParagraph to insert after the
        /// given WordParagraph instead of at the end of the document.</param>
        /// <returns>The inserted WordParagraph.</returns>
        public WordParagraph AddParagraph(WordParagraph? wordParagraph = null) {
            if (wordParagraph == null) return CreateParagraphAfterSelf();
            EnsureParagraphCanBeInserted(_document, ParagraphNode, wordParagraph, "insert a paragraph after the current paragraph");
            OfficeXmlNode source = ParagraphNode;
            OfficeXmlNode content = wordParagraph.ParagraphNode;
            if (source.Tree != content.Tree || source.IsSdk != content.IsSdk) {
                // A standalone paragraph and its existing runs still share the SDK's detached objects.
                WordConverterNodes.ResolveParagraphInsertNodes(this, wordParagraph, out source, out content);
            }
            if (source.Parent.IsNone) throw new InvalidOperationException("The paragraph must be attached before adding a sibling.");
            if (content.Parent.Exists) throw new InvalidOperationException("The supplied paragraph is already attached.");
            source.InsertAfterSelf(content);
            MarkInlineEdit(source);
            wordParagraph.RefreshParent();
            return wordParagraph;
        }

        /// <summary>
        /// Add a paragraph with the given text to the end of the document.
        /// </summary>
        /// <param name="text">The text to fill the paragraph with.</param>
        /// <returns> The appended WordParagraph.</returns>
        public WordParagraph AddParagraph(string text) => CreateParagraphAfterSelf(text ?? string.Empty);

        /// <summary>Inserts a new, empty paragraph immediately after this paragraph.</summary>
        public WordParagraph AddParagraphAfterSelf() => CreateParagraphAfterSelf();

        private WordParagraph CreateParagraphAfterSelf(string? text = null) => CreateSiblingParagraph(text, after: true);

        private WordParagraph CreateSiblingParagraph(string? text, bool after) {
            OfficeXmlNode source = ParagraphNode;
            if (source.Parent.IsNone) throw new InvalidOperationException("The paragraph must be attached before adding a sibling.");
            OfficeXmlNode paragraph = source.Parent.CreateElement(W, "p");
            paragraph.Append(paragraph.CreateElement(W, "pPr"));
            if (text != null) Wrap(_document, paragraph).Text = text;
            MarkInlineEdit(source);
            OfficeXmlNode attached = source.Parent.InsertBefore(paragraph, after ? source.NextSibling : source);
            WordParagraph result = Wrap(_document, attached, attached.WElements("r").LastOrDefault());
            result.RefreshParent();
            return result;
        }

        /// <summary>
        /// Add paragraph after self but by allowing to specify section
        /// </summary>
        /// <param name="section">The section to add the paragraph to. When paragraph is given this has no effect.</param>
        /// <param name="paragraph">The optional paragraph to add the paragraph to.</param>
        /// <returns>The new WordParagraph</returns>
        public WordParagraph AddParagraphAfterSelf(WordSection section, WordParagraph? paragraph = null) {
            if (!ReferenceEquals(section._document, this._document)) {
                throw new InvalidOperationException("Cannot add a paragraph using a section from a different document.");
            }

            var owningSection = FindBodySection(_document, ParagraphNode);
            if (owningSection != null) {
                if (!ReferenceEquals(owningSection, section)) {
                    throw new InvalidOperationException("The provided section does not match the section of the current paragraph.");
                }
            } else {
                OfficeXmlNode currentSection = GetSectionPropertiesForElement(ParagraphNode);
                if (currentSection.Exists && !AreSectionsEquivalent(currentSection, section.SectionNode)) {
                    throw new InvalidOperationException("The provided section does not match the section of the current paragraph.");
                }
            }

            return AddParagraph(paragraph);
        }

        internal static void EnsureParagraphCanBeInserted(WordDocument document, OfficeXmlNode anchor, WordParagraph candidate, string operationDescription) {
            ArgumentNullException.ThrowIfNull(candidate);

            if (candidate._document != null && !ReferenceEquals(candidate._document, document)) {
                throw new InvalidOperationException($"Cannot {operationDescription} because the supplied paragraph belongs to a different document. Clone the paragraph or create it within the target document instead.");
            }

            if (candidate._document == null) {
                candidate._document = document;
                candidate.InvalidateParent();
            }

            OfficeXmlNode node = candidate.ParagraphNode;
            if (node.Parent.IsNone) return;

            OfficeXmlNode anchorContainer = GetTopLevelContainer(anchor);
            OfficeXmlNode candidateContainer = GetTopLevelContainer(node);
            if (anchorContainer != candidateContainer) {
                throw new InvalidOperationException($"Cannot {operationDescription} because the supplied paragraph resides in '{DescribeContainer(candidateContainer)}' while the target is in '{DescribeContainer(anchorContainer)}'. Provide a paragraph from the same section or clone it first.");
            }

            if (anchorContainer.Is(W, "body")) {
                WordSection? anchorSection = anchor == anchorContainer ? document.Sections.LastOrDefault() : FindBodySection(document, anchor);
                WordSection? candidateSection = FindBodySection(document, node);
                bool sameSection = anchorSection != null && candidateSection != null
                    ? ReferenceEquals(anchorSection, candidateSection)
                    : AreSectionsEquivalent(GetSectionPropertiesForElement(anchor), GetSectionPropertiesForElement(node));
                if (!sameSection) {
                    throw new InvalidOperationException($"Cannot {operationDescription} because the supplied paragraph originates from a different section. Provide a paragraph from the same section or clone it first.");
                }
            }

            candidate.InvalidateParent();
        }

        /// <summary>
        /// Add a paragraph before the paragraph that AddParagraphBeforeSelf was called on.
        /// </summary>
        /// <returns>The inserted paragraph</returns>
        public WordParagraph AddParagraphBeforeSelf() => CreateSiblingParagraph(text: null, after: false);
    }
}
