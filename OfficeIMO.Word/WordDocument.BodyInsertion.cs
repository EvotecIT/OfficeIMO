using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.Word.OpenXml.WordXml;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    public partial class WordDocument {
        // Open XML InsertBefore searches for the previous sibling. Reuse the last
        // appended block only while its current links still prove it is the boundary's predecessor.
        private OpenXmlElement? _lastAppendedBodyBlock;

        internal void AppendBlockToBody(OpenXmlElement element) => AppendBlockToBody(BodyRoot, element);

        internal OfficeXmlNode InsertAuthoredBodyBlock(OfficeXmlNode body, OfficeXmlNode block) {
            if (body.SdkElement is Body sdkBody && block.SdkElement is OpenXmlElement sdkBlock) {
                AppendBlockToBody(sdkBody, sdkBlock);
                return block;
            }
            OfficeXmlNode inserted = body.InsertBefore(block, GetBodyInsertionBoundary(body));
            _ownedModel?.MarkChanged();
            return inserted;
        }

        private void AppendBlockToBody(Body body, OpenXmlElement element) {
            ArgumentNullException.ThrowIfNull(element);

            if (element.Parent != null) {
                element.Remove();
            }

            OpenXmlElement? boundary = GetBodyInsertionBoundary(body);
            if (boundary != null) {
                InsertBodyBlockBefore(body, element, boundary);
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

            OfficeXmlNode boundary = GetBodyInsertionBoundary(body);
            OfficeXmlNode inserted = body.InsertFragment(fragment, boundary, OfficeXmlNode.FromSdk(_lastAppendedBodyBlock));
            _lastAppendedBodyBlock = inserted.SdkElement as OpenXmlElement;
            model?.MarkChanged();
            // The owned model caches whether the body holds a field or content control; imported markup can add one.
            if (model != null && ContainsFieldOrContentControl(inserted)) model.NoteBodyFieldAdded();
            WordParagraph paragraph = inserted.Tree is { } tree ? WordParagraph.CreateOwned(this, tree, inserted.Node) : this.ParagraphView(inserted);
            paragraph.Parent = Sections.Count > 0 ? Sections[Sections.Count - 1] : null;
            InvalidateIdentifierState();
            return paragraph;
        }

        private static bool ContainsFieldOrContentControl(OfficeXmlNode paragraph) =>
            paragraph.DescendantElements().Any(element => element.NamespaceId == W &&
                element.LocalName is "sdt" or "fldSimple" or "instrText" or "fldChar");

        internal OpenXmlElement? GetBodyInsertionBoundary() => GetBodyInsertionBoundary(BodyRoot);

        private static OpenXmlElement? GetBodyInsertionBoundary(Body body) =>
            body.LastChild is SectionProperties final ? final : GetBodyInsertionBoundary(OfficeXmlNode.FromSdk(body)).SdkElement as OpenXmlElement;

        internal static OfficeXmlNode GetBodyInsertionBoundary(OfficeXmlNode body) {
            OfficeXmlNode last = body.LastChild;
            if (last.Is(W, "sectPr") && last.IsModelElement()) return last;
            OfficeXmlNode extensions = WordTableXml.TerminalExtension(body);
            OfficeXmlNode beforeExtensions = extensions.PreviousSibling;
            if (beforeExtensions.Is(W, "sectPr") && beforeExtensions.IsModelElement()) return beforeExtensions;
            OfficeXmlNode closing = body.ModelChildren("sectPr").LastOrDefault();
            if (closing.IsNone) return extensions;
            PlaceClosingSection(body, closing, extensions);
            return closing;
        }

        internal static void PlaceClosingSection(OfficeXmlNode body, OfficeXmlNode closing, OfficeXmlNode extensions) {
            if (closing.Parent == body && closing.NextSibling == extensions) return;
            closing.Remove();
            body.InsertBefore(closing, extensions);
        }
    }
}
