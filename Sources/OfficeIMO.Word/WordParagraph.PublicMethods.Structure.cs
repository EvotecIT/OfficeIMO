using OfficeIMO.Core.Internal.OpenXml;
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
        [PowerForge.Fluent.FluentScope]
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
            if (_document.RecordsRevisions && TryRecordRemoval()) return;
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
            if (Hyperlink != null) RemoveHyperlink();
            if (!owned || _ownedFieldProjection) {
                WordField? field = Field;
                if (field?.Field != null) field.Remove();
            }

            paragraph = ParagraphNode;
            if (paragraph.Parent.IsNone) return;
            bool multipleRuns = CountWrappedRuns(paragraph, 2) > 1;
            OfficeXmlNode removal = multipleRuns ? InlineRunNode : paragraph;
            if (removal.IsNone) return;
            if (multipleRuns && removal.Parent != paragraph) {
                OfficeXmlNode wrapper = removal.Parent;
                if (IsTransparentRunWrapper(wrapper)) {
                    // A run in a smart tag or custom XML wrapper goes on its own, with any wrapper it leaves empty.
                    _document.RemoveContentWithOwnedParts(removal);
                    while (wrapper != paragraph && IsTransparentRunWrapper(wrapper) &&
                           !wrapper.Elements().Any(child => !child.IsW("smartTagPr") && !child.IsW("customXmlPr"))) {
                        OfficeXmlNode parent = wrapper.Parent;
                        wrapper.Remove();
                        wrapper = parent;
                    }
                    return;
                }
                // The image can be in an insertion or another inline wrapper with its own sibling content.
                Image?.Remove();
                return;
            }
            _document.RemoveContentWithOwnedParts(removal);
        }

        /// <summary>
        /// Counts the runs the paragraph holds directly or through smart tag and custom XML wrappers, which the paragraph
        /// projection shows as its own runs, stopping at <paramref name="limit"/>.
        /// </summary>
        private static int CountWrappedRuns(OfficeXmlNode container, int limit) {
            int count = 0;
            foreach (OfficeXmlNode child in container.Elements()) {
                if (child.IsW("r")) count++;
                else if (IsTransparentRunWrapper(child)) count += CountWrappedRuns(child, limit - count);
                if (count >= limit) break;
            }
            return count;
        }

        private static bool IsTransparentRunWrapper(OfficeXmlNode element) => element.IsW("smartTag") || element.IsW("customXml");

        /// <summary>
        /// Records the removal as a tracked change: the run this paragraph wraps when the paragraph holds other runs, or
        /// the whole paragraph and its mark otherwise. Content controls and equations are removed without a revision, as
        /// is a paragraph the current author inserted.
        /// </summary>
        private bool TryRecordRemoval() {
            OfficeXmlNode paragraph = ParagraphNode;
            if (paragraph.IsNone || paragraph.Parent.IsNone || !InlineControl.IsNone || !InlineEquationNode.IsNone) return false;
            List<OfficeXmlNode> runs = WordRevisionRecorder.LiveRuns(paragraph);
            if (_ownedFieldProjection && Field is { } field) {
                if (!RecordFieldRemoval(field, runs)) return false;
                MarkInlineEdit(paragraph);
                return true;
            }
            OfficeXmlNode run = InlineRunNode;
            if (!run.IsNone && (runs.Count > 1 || !run.Ancestor(W, "hyperlink").IsNone)) {
                WordRevisionRecorder.MarkDeleted(_document, run);
                MarkInlineEdit(paragraph);
                return true;
            }
            if (!WordRevisionRecorder.RecordRemovedParagraph(_document, paragraph)) return false;
            MarkInlineEdit(paragraph);
            return true;
        }

        /// <summary>
        /// Records the removal of the field this paragraph projects, leaving the paragraph's other content as it is. A
        /// simple field is first written as field characters, since a deletion can only hold runs. When the field is all
        /// the paragraph holds, the paragraph and its mark are removed with it. Returns false when the paragraph is the
        /// current author's own insertion, so it is removed without a revision.
        /// </summary>
        private bool RecordFieldRemoval(WordField field, List<OfficeXmlNode> runs) {
            (OfficeXmlNode simple, List<OfficeXmlNode> fieldRuns) = field.CurrentNodes();
            if (!simple.Exists) {
                // Content sharing a run with the field's markers gets a run of its own first, so it counts as content
                // outside the field.
                SplitFieldBoundaryRuns(fieldRuns);
                runs = WordRevisionRecorder.LiveRuns(ParagraphNode);
            }
            var content = new HashSet<OfficeXmlNode>(simple.Exists ? WordRevisionRecorder.LiveRuns(simple) : fieldRuns);
            bool wholeParagraph = runs.All(content.Contains);
            if (wholeParagraph && WordRevisionRecorder.IsOwnInsertedParagraph(_document, ParagraphNode)) return false;
            var otherContent = new List<OfficeXmlNode>();
            List<OfficeXmlNode> expanded = field.ExpandSimpleFieldToRuns(otherContent);
            foreach (OfficeXmlNode fieldContent in otherContent) WordRevisionRecorder.MarkDeleted(_document, fieldContent);
            // The paragraph's runs now include the field's instruction, so recording the paragraph covers the whole field.
            if (wholeParagraph) return WordRevisionRecorder.RecordRemovedParagraph(_document, ParagraphNode);
            foreach (OfficeXmlNode fieldContent in expanded.ToArray()) WordRevisionRecorder.MarkDeleted(_document, fieldContent);
            return true;
        }

        /// <summary>
        /// Moves content that shares a run with the field's first or last marker, such as text after the end marker,
        /// into a run of its own, so deleting the field's runs leaves that content as it is.
        /// </summary>
        private static void SplitFieldBoundaryRuns(List<OfficeXmlNode> runs) {
            if (runs.Count == 0) return;
            OfficeXmlNode first = runs[0];
            OfficeXmlNode begin = first.Children(W, "fldChar").ToList().FirstOrDefault(marker => marker.Attribute(W, "fldCharType") == "begin");
            if (begin.Exists) {
                List<OfficeXmlNode> before = first.Children().ToList().TakeWhile(child => child != begin).Where(child => !child.Is(W, "rPr")).ToList();
                if (before.Count > 0) first.Parent.InsertBefore(RunWith(first, before), first);
            }
            OfficeXmlNode last = runs[runs.Count - 1];
            OfficeXmlNode end = last.Children(W, "fldChar").ToList().LastOrDefault(marker => marker.Attribute(W, "fldCharType") == "end");
            if (end.Exists) {
                List<OfficeXmlNode> after = last.Children().ToList().SkipWhile(child => child != end).Skip(1).ToList();
                if (after.Count > 0) last.Parent.InsertBefore(RunWith(last, after), last.NextSibling);
            }

            static OfficeXmlNode RunWith(OfficeXmlNode source, List<OfficeXmlNode> children) {
                OfficeXmlNode run = source.CreateElement(W, "r");
                OfficeXmlNode properties = source.Child(W, "rPr");
                if (properties.Exists) run.Append(properties.Clone());
                foreach (OfficeXmlNode child in children) {
                    child.Remove();
                    run.Append(child);
                }
                return run;
            }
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
            EnsureParagraphCanBeInserted(this._document, ParagraphNode, wordParagraph,
                "insert a paragraph after the current paragraph", this);

            OfficeXmlNode source = ParagraphNode;
            OfficeXmlNode inserted = wordParagraph.ParagraphNode;
            if (source.Parent.IsNone) throw new InvalidOperationException("The paragraph must be attached before adding a sibling.");
            if (inserted.Parent.Exists) throw new InvalidOperationException("The supplied paragraph is already attached.");
            // A paragraph detached in another tree, such as the body's for a paragraph added in a header, is copied here.
            wordParagraph.InsertDetached(_document, source.Parent, source.NextSibling);
            WordRevisionRecorder.RecordInsertedParagraph(_document, wordParagraph.ParagraphNode);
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
            WordRevisionRecorder.RecordInsertedParagraph(_document, attached);
            WordParagraph result = Wrap(_document, attached, WordRevisionRecorder.LiveRuns(attached).LastOrDefault()).AsWholeParagraph();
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

            var owningSection = GetSectionForParagraph(this._document, this);
            if (owningSection != null) {
                if (!ReferenceEquals(owningSection, section)) {
                    throw new InvalidOperationException("The provided section does not match the section of the current paragraph.");
                }
            } else {
                OfficeXmlNode currentSection = GetSectionPropertiesForElement(ParagraphNode);
                if (!currentSection.IsNone && !AreSectionsEquivalent(currentSection, section.SectionNode)) {
                    throw new InvalidOperationException("The provided section does not match the section of the current paragraph.");
                }
            }

            return AddParagraph(paragraph);
        }

        internal static void EnsureParagraphCanBeInserted(WordDocument document, OfficeXmlNode anchorElement, WordParagraph candidate, string operationDescription, WordParagraph? anchorParagraph = null) {
            ArgumentNullException.ThrowIfNull(candidate);

            if (candidate._document?._movedNodes != null) candidate.FollowMovedNodes();
            if (candidate._document != null && !ReferenceEquals(candidate._document, document) &&
                !candidate._document.IsDetachedParagraphHost) {
                throw new InvalidOperationException($"Cannot {operationDescription} because the supplied paragraph belongs to a different document. Clone the paragraph or create it within the target document instead.");
            }

            if (candidate._document == null) {
                candidate._document = document;
                candidate.InvalidateParent();
            }

            if (candidate.ParagraphNode.Parent.IsNone) {
                return;
            }

            OfficeXmlNode anchorContainer = GetTopLevelContainer(anchorElement);
            OfficeXmlNode candidateContainer = GetTopLevelContainer(candidate.ParagraphNode);

            if (anchorContainer != candidateContainer) {
                throw new InvalidOperationException($"Cannot {operationDescription} because the supplied paragraph resides in '{DescribeContainer(candidateContainer)}' while the target is in '{DescribeContainer(anchorContainer)}'. Provide a paragraph from the same section or clone it first.");
            }

            if (anchorContainer.Is(W, "body")) {
                WordSection? anchorSection = anchorParagraph != null
                    ? GetSectionForParagraph(document, anchorParagraph)
                    : document.Sections.LastOrDefault();
                WordSection? candidateSection = GetSectionForParagraph(document, candidate);

                if (anchorSection != null && candidateSection != null) {
                    if (!ReferenceEquals(anchorSection, candidateSection)) {
                        throw new InvalidOperationException($"Cannot {operationDescription} because the supplied paragraph originates from a different section. Provide a paragraph from the same section or clone it first.");
                    }
                    return;
                }

                OfficeXmlNode anchorSectionProps = GetSectionPropertiesForElement(anchorElement);
                OfficeXmlNode candidateSectionProps = GetSectionPropertiesForElement(candidate.ParagraphNode);
                if (!AreSectionsEquivalent(anchorSectionProps, candidateSectionProps)) {
                    throw new InvalidOperationException($"Cannot {operationDescription} because the supplied paragraph originates from a different section. Provide a paragraph from the same section or clone it first.");
                }
            }

            candidate.InvalidateParent();
        }

        private static OfficeXmlNode GetSectionPropertiesForElement(OfficeXmlNode element) {
            OfficeXmlNode topLevel = GetTopLevelContainer(element);
            if (topLevel.IsNone) {
                return default;
            }

            if (topLevel.Is(W, "body")) {
                OfficeXmlNode bodyChild = GetBodyChildContainer(element);
                if (!bodyChild.IsNone && bodyChild.Parent.Is(W, "body")) {
                    return GetSectionPropertiesForBodyChild(bodyChild.Parent, bodyChild);
                }

                return GetLastSectionProperties(topLevel);
            }

            if (topLevel.Parent.Is(W, "body")) {
                return GetSectionPropertiesForBodyChild(topLevel.Parent, topLevel);
            }

            return default;
        }

        private static OfficeXmlNode GetSectionPropertiesForBodyChild(OfficeXmlNode body, OfficeXmlNode bodyChild) {
            OfficeXmlNode ownBoundary = GetSectionBoundaryProperties(bodyChild);
            if (!ownBoundary.IsNone) {
                return ownBoundary;
            }

            bool foundElement = false;
            foreach (OfficeXmlNode child in body.Elements()) {
                if (child == bodyChild) {
                    foundElement = true;
                    continue;
                }

                if (foundElement) {
                    OfficeXmlNode nextBoundary = GetSectionBoundaryProperties(child);
                    if (!nextBoundary.IsNone) {
                        return nextBoundary;
                    }
                }
            }

            return body.ModelChildren("sectPr").LastOrDefault();
        }

        private static OfficeXmlNode GetSectionBoundaryProperties(OfficeXmlNode element) {
            // Only the typed paragraph and section properties count, as the typed walk this replaces read them.
            if (element.IsModel("p")) return element.ModelChild("pPr").ModelChild("sectPr");
            return element.IsModel("sectPr") ? element : default;
        }

        private static OfficeXmlNode GetLastSectionProperties(OfficeXmlNode body) {
            OfficeXmlNode last = default;
            foreach (OfficeXmlNode child in body.Elements()) {
                OfficeXmlNode boundary = GetSectionBoundaryProperties(child);
                if (!boundary.IsNone) {
                    last = boundary;
                }
            }

            return last.IsNone ? body.ModelChildren("sectPr").LastOrDefault() : last;
        }

        private static OfficeXmlNode GetTopLevelContainer(OfficeXmlNode element) {
            OfficeXmlNode current = element;
            while (!current.Parent.IsNone && !current.Is(W, "body") && !current.Is(W, "hdr") && !current.Is(W, "ftr")) {
                current = current.Parent;
            }
            return current;
        }

        private static bool AreSectionsEquivalent(OfficeXmlNode left, OfficeXmlNode right) {
            if (left.IsNone || right.IsNone) {
                return left.IsNone && right.IsNone;
            }

            if (left == right) {
                return true;
            }

            return left.OuterXml().SequenceEqual(right.OuterXml());
        }

        private static string DescribeContainer(OfficeXmlNode container) {
            if (container.IsNone) {
                return "an unknown container";
            }

            if (container.Is(W, "body")) return "the document body";
            if (container.Is(W, "hdr")) return "a document header";
            if (container.Is(W, "ftr")) return "a document footer";
            return container.LocalName;
        }

        private static WordSection? GetSectionForParagraph(WordDocument document, WordParagraph paragraph) {
            foreach (var section in document.Sections) {
                if (section.Paragraphs.Any(p => p.ParagraphNode == paragraph.ParagraphNode)) {
                    return section;
                }
            }

            return null;
        }

        /// <summary>
        /// Add a paragraph before the paragraph that AddParagraphBeforeSelf was called on.
        /// </summary>
        /// <returns>The inserted paragraph</returns>
        public WordParagraph AddParagraphBeforeSelf() => CreateSiblingParagraph(text: null, after: false);
    }
}
