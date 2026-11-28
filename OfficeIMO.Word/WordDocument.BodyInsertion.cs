using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.Word.OpenXml.WordXml;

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
