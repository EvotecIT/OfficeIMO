using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using System.Reflection;
using System.Xml.Linq;
using MathParagraph = DocumentFormat.OpenXml.Math.Paragraph;
using OfficeMath = DocumentFormat.OpenXml.Math.OfficeMath;
using V = DocumentFormat.OpenXml.Vml;
using W14 = DocumentFormat.OpenXml.Office2010.Word;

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

            bool owned = paragraph.Tree != null;
            if (!owned || _ownedBookmarkNode != NoNode) Bookmark?.Remove();
            Break?.Remove();
            if (ParagraphNode.Parent.IsNone) return;
            Equation?.Remove();
            if (Hyperlink != null) RemoveHyperLink();
            if (!owned || InlineRunNode.SelectedChildren().Any(child => child.Is(W, "drawing") || child.Is(W, "pict")))
                Image?.Remove();
            if (!owned) StructuredDocumentTag?.Remove();
            if (!owned || _ownedFieldProjection) {
                WordField? field = Field;
                if (field?.Field != null) field.Remove();
            }

            paragraph = ParagraphNode;
            if (paragraph.Parent.IsNone) return;
            OfficeXmlNode first = paragraph.WChild("r");
            bool multipleRuns = !first.IsNone && !first.NextSiblingNamed(W, "r").IsNone;
            OfficeXmlNode removal = multipleRuns ? InlineRunNode : paragraph;
            if (removal.IsNone || (multipleRuns && removal.Parent != paragraph)) return;
            if (removal.Tree != null) RemoveOwnedInlineContent(paragraph, removal);
            else WordDocument.RemoveWithOwnedParts((OpenXmlElement)removal.SdkElement!);
        }

        private void RemoveOwnedInlineContent(OfficeXmlNode paragraph, OfficeXmlNode element) {
            var ids = new HashSet<string>(RelationshipIds(element), StringComparer.Ordinal);
            WordPartView? part = ids.Count == 0 ? null : WordPackageView.PartContaining(_document, paragraph);
            MarkInlineEdit(paragraph);
            element.Remove();
            if (part == null) return;

            // Surviving opaque content can still reference a part even when it has no visible inline object.
            ids.ExceptWith(RelationshipIds(part.Root, includeOpaque: true));
            const string chart = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "chart";
            string[] targets = part.Relationships.Where(relationship => ids.Contains(relationship.Id) &&
                    relationship.Type is WordPackageView.ImageRelationshipType or chart && !relationship.IsExternal)
                .Select(relationship => relationship.Target).OfType<string>().ToArray();
            if (targets.Length == 0) return;

            OfficeOpcEditablePackage package = part.Package.OwnedPackage;
            OfficeXmlTree tree = package.GetRelationships(part.PartName);
            var root = new OfficeXmlNode(tree, tree.Root);
            foreach (OfficeXmlNode relationship in root.Elements(OfficeXmlNamespaces.PackageRelationships, "Relationship").ToList()) {
                string? id = relationship.Attribute("Id");
                if (id != null && ids.Contains(id) && package.GetRelationshipTarget(part.PartName, id) is { } target &&
                    targets.Contains(target, StringComparer.Ordinal)) relationship.Remove();
            }
        }

        private static IEnumerable<string> RelationshipIds(OfficeXmlNode root, bool includeOpaque = false) {
            string namespaceUri = OfficeXmlNamespaces.KnownUri(WordXml.R)!;
            IEnumerable<OfficeXmlNode> children = includeOpaque ? root.DescendantElements() : WordFieldInventory.EnumerateFieldContent(root);
            foreach (OfficeXmlNode node in children.Prepend(root)) {
                foreach (OfficeXmlAttribute attribute in node.Attributes()) {
                    if (attribute.NamespaceUri == namespaceUri) yield return attribute.Value;
                }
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
            EnsureParagraphCanBeInserted(this._document, this._paragraph, wordParagraph,
                "insert a paragraph after the current paragraph", this);

            this._paragraph.InsertAfterSelf(wordParagraph._paragraph);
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

        private WordParagraph CreateParagraphAfterSelf(string? text = null) {
            OfficeXmlNode source = ParagraphNode;
            if (source.Parent.IsNone) throw new InvalidOperationException("The paragraph must be attached before adding a sibling.");
            OfficeXmlNode paragraph = source.Parent.CreateElement(W, "p");
            paragraph.Append(paragraph.CreateElement(W, "pPr"));
            if (text != null) Wrap(_document, paragraph).Text = text;
            MarkInlineEdit(source);
            OfficeXmlNode attached = source.InsertAfterSelf(paragraph);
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

            var owningSection = GetSectionForParagraph(this._document, this);
            if (owningSection != null) {
                if (!ReferenceEquals(owningSection, section)) {
                    throw new InvalidOperationException("The provided section does not match the section of the current paragraph.");
                }
            } else {
                var currentSection = GetSectionPropertiesForElement(this._paragraph);
                if (currentSection != null && !AreSectionsEquivalent(currentSection, section._sectionProperties)) {
                    throw new InvalidOperationException("The provided section does not match the section of the current paragraph.");
                }
            }

            if (paragraph is null) {
                paragraph = new WordParagraph(section._document, true, false);
            } else {
                EnsureParagraphCanBeInserted(this._document, this._paragraph, paragraph,
                    "insert a paragraph after the current paragraph", this);
            }

            this._paragraph.InsertAfterSelf(paragraph._paragraph);
            paragraph.RefreshParent();
            return paragraph;
        }

        internal static void EnsureParagraphCanBeInserted(WordDocument document, OpenXmlElement anchorElement, WordParagraph candidate, string operationDescription, WordParagraph? anchorParagraph = null) {
            ArgumentNullException.ThrowIfNull(candidate);

            if (candidate._document != null && !ReferenceEquals(candidate._document, document)) {
                throw new InvalidOperationException($"Cannot {operationDescription} because the supplied paragraph belongs to a different document. Clone the paragraph or create it within the target document instead.");
            }

            if (candidate._document == null) {
                candidate._document = document;
                candidate.InvalidateParent();
            }

            if (candidate._paragraph.Parent == null) {
                return;
            }

            var anchorContainer = GetTopLevelContainer(anchorElement);
            var candidateContainer = GetTopLevelContainer(candidate._paragraph);

            if (!ReferenceEquals(anchorContainer, candidateContainer)) {
                throw new InvalidOperationException($"Cannot {operationDescription} because the supplied paragraph resides in '{DescribeContainer(candidateContainer)}' while the target is in '{DescribeContainer(anchorContainer)}'. Provide a paragraph from the same section or clone it first.");
            }

            if (anchorContainer is Body) {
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

                var anchorSectionProps = GetSectionPropertiesForElement(anchorElement);
                var candidateSectionProps = GetSectionPropertiesForElement(candidate._paragraph);
                if (!AreSectionsEquivalent(anchorSectionProps, candidateSectionProps)) {
                    throw new InvalidOperationException($"Cannot {operationDescription} because the supplied paragraph originates from a different section. Provide a paragraph from the same section or clone it first.");
                }
            }

            candidate.InvalidateParent();
        }

        private static SectionProperties? GetSectionPropertiesForElement(OpenXmlElement element) {
            var topLevel = GetTopLevelContainer(element);
            if (topLevel is null) {
                return null;
            }

            if (topLevel is Body bodyElement) {
                OpenXmlElement? bodyChild = GetBodyChildContainer(element);
                if (bodyChild?.Parent is Body owningBody) {
                    return GetSectionPropertiesForBodyChild(owningBody, bodyChild);
                }

                return GetLastSectionProperties(bodyElement);
            }

            if (topLevel.Parent is Body body) {
                return GetSectionPropertiesForBodyChild(body, topLevel);
            }

            return null;
        }

        private static SectionProperties? GetSectionPropertiesForBodyChild(Body body, OpenXmlElement bodyChild) {
            SectionProperties? ownBoundary = GetSectionBoundaryProperties(bodyChild);
            if (ownBoundary != null) {
                return ownBoundary;
            }

            bool foundElement = false;
            foreach (var child in body.ChildElements) {
                if (ReferenceEquals(child, bodyChild)) {
                    foundElement = true;
                    continue;
                }

                if (foundElement) {
                    SectionProperties? nextBoundary = GetSectionBoundaryProperties(child);
                    if (nextBoundary != null) {
                        return nextBoundary;
                    }
                }
            }

            return body.Elements<SectionProperties>().LastOrDefault();
        }

        private static SectionProperties? GetSectionBoundaryProperties(OpenXmlElement element) {
            return element switch {
                Paragraph paragraph => paragraph.ParagraphProperties?.SectionProperties,
                SectionProperties sectionProperties => sectionProperties,
                _ => null
            };
        }

        private static SectionProperties? GetLastSectionProperties(Body body) {
            SectionProperties? last = null;
            foreach (var child in body.ChildElements) {
                switch (child) {
                    case Paragraph paragraph:
                        var sp = paragraph.ParagraphProperties?.SectionProperties;
                        if (sp != null) {
                            last = sp;
                        }
                        break;
                    case SectionProperties sectionProperties:
                        last = sectionProperties;
                        break;
                }
            }

            return last ?? body.Elements<SectionProperties>().LastOrDefault();
        }

        private static OpenXmlElement? GetTopLevelContainer(OpenXmlElement element) {
            OpenXmlElement? current = element;
            while (current.Parent != null && current is not Body && current is not Header && current is not Footer) {
                current = current.Parent;
            }
            return current;
        }

        private static bool AreSectionsEquivalent(SectionProperties? left, SectionProperties? right) {
            if (left == null || right == null) {
                return left == right;
            }

            if (ReferenceEquals(left, right)) {
                return true;
            }

            return string.Equals(left.OuterXml, right.OuterXml, StringComparison.Ordinal);
        }

        private static string DescribeContainer(OpenXmlElement? container) {
            if (container is null) {
                return "an unknown container";
            }

            return container switch {
                Body => "the document body",
                Header => "a document header",
                Footer => "a document footer",
                _ => container.GetType().Name
            };
        }

        private static WordSection? GetSectionForParagraph(WordDocument document, WordParagraph paragraph) {
            foreach (var section in document.Sections) {
                if (section.Paragraphs.Any(p => ReferenceEquals(p._paragraph, paragraph._paragraph))) {
                    return section;
                }
            }

            return null;
        }

        /// <summary>
        /// Add a paragraph before the paragraph that AddParagraphBeforeSelf was called on.
        /// </summary>
        /// <returns>The inserted paragraph</returns>
        public WordParagraph AddParagraphBeforeSelf() {
            WordParagraph paragraph = new WordParagraph(this._document, true, false);
            this._paragraph.InsertBeforeSelf(paragraph._paragraph);
            //document.Paragraphs.Add(paragraph);
            paragraph.RefreshParent();
            return paragraph;
        }
    }
}
