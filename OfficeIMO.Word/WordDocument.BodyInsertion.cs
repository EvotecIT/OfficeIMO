using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    public partial class WordDocument {
        // Open XML InsertBefore searches for the previous sibling. Reuse the last
        // appended block only while its current links still prove it is the boundary's predecessor.
        private OpenXmlElement? _lastAppendedBodyBlock;

        internal void AppendBlockToBody(OpenXmlElement element) => AppendBlockToBody(BodyRoot, element);

        private void AppendBlockToBody(Body body, OpenXmlElement element) {
            ArgumentNullException.ThrowIfNull(element);

            if (element.Parent != null) {
                element.Remove();
            }

            var finalSectionProperties = GetFinalSectionPropertiesInsertionBoundary(body);
            if (finalSectionProperties != null) {
                InsertBodyBlockBefore(body, element, finalSectionProperties);
            } else {
                body.AppendChild(element);
                _lastAppendedBodyBlock = element;
            }
        }

        /// <summary>Inserts a body block before <paramref name="boundary"/>, a direct child of the body.</summary>
        internal void InsertBodyBlockBefore(Body body, OpenXmlElement element, OpenXmlElement boundary) {
            if (_lastAppendedBodyBlock?.Parent == body
                && ReferenceEquals(_lastAppendedBodyBlock.NextSibling(), boundary)) {
                body.InsertAfter(element, _lastAppendedBodyBlock);
            } else {
                body.InsertBefore(element, boundary);
            }
            _lastAppendedBodyBlock = element;
        }

        /// <summary>Inserts raw paragraph XML before the closing body properties and preserves the original markup.</summary>
        internal WordParagraph AppendParagraphMarkup(string xml) {
            WordPackageModel? model = _ownedModel;
            OfficeXmlNamespaces.Table namespaces = model?.Document.Namespaces ?? new OfficeXmlNamespaces.Table();
            byte[] bytes = System.Text.Encoding.UTF8.GetBytes(xml);
            OfficeXmlTree fragment = OfficeXmlTree.Parse(bytes, bytes.Length, namespaces);
            if (!fragment.IsElement(fragment.Root, WordXml.W, "p")) {
                throw new ArgumentException("The XML must have a WordprocessingML paragraph as its root element.", nameof(xml));
            }

            OfficeXmlNode body;
            if (model != null) {
                WordOwnedEdits.PrepareBodyEdit(model);
                body = new OfficeXmlNode(model.Document, model.Body);
            } else {
                body = OfficeXmlNode.FromSdk(TryGetBodyRoot());
            }
            if (body.IsNone) throw new InvalidOperationException("Document body is missing.");

            OfficeXmlNode boundary = GetParagraphMarkupBoundary(body);
            OfficeXmlNode inserted = body.InsertFragment(fragment, boundary, OfficeXmlNode.FromSdk(_lastAppendedBodyBlock));
            _lastAppendedBodyBlock = inserted.SdkElement as OpenXmlElement;
            model?.MarkChanged();
            WordParagraph paragraph = inserted.Tree is { } tree ? WordParagraph.CreateOwned(this, tree, inserted.Node) : this.ParagraphView(inserted);
            paragraph.Parent = Sections.Count > 0 ? Sections[Sections.Count - 1] : null;
            InvalidateIdentifierState();
            return paragraph;
        }

        private static OfficeXmlNode GetParagraphMarkupBoundary(OfficeXmlNode body) {
            OfficeXmlNode last = body.LastChild;
            OfficeXmlNode suffix = last.LocalName == "extLst" ? last : default;
            OfficeXmlNode section = body.LastChild(WordXml.W, "sectPr");
            if (section.IsNone) return suffix;

            if (!section.NextSibling.Equals(suffix)) {
                section.Remove();
                section = body.InsertBefore(section, suffix);
            }
            return section;
        }

        internal SectionProperties? GetFinalSectionPropertiesInsertionBoundary() => GetFinalSectionPropertiesInsertionBoundary(BodyRoot);

        private static SectionProperties? GetFinalSectionPropertiesInsertionBoundary(Body body) {
            var finalSectionProperties = body.LastChild as SectionProperties;
            if (finalSectionProperties != null) {
                return finalSectionProperties;
            }

            finalSectionProperties = body.Elements<SectionProperties>().LastOrDefault();
            if (finalSectionProperties != null && !ReferenceEquals(body.ChildElements.LastOrDefault(), finalSectionProperties)) {
                finalSectionProperties.Remove();
                body.AppendChild(finalSectionProperties);
            }

            return finalSectionProperties;
        }
    }
}
