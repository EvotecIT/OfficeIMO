using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.Word.OpenXml.WordXml;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    public partial class WordDocument {
        internal OfficeXmlNode InsertAuthoredBodyBlock(OfficeXmlNode body, OfficeXmlNode block) {
            OfficeXmlNode inserted = body.InsertBefore(block, GetBodyInsertionBoundary(body));
            _ownedModel?.MarkChanged();
            return inserted;
        }

        /// <summary>Inserts raw paragraph XML before the closing body properties and preserves the original markup.</summary>
        internal WordParagraph AppendParagraphMarkup(string xml) {
            WordPackageModel model = Model;
            OfficeXmlNamespaces.Table namespaces = model.Document.Namespaces;
            byte[] bytes = System.Text.Encoding.UTF8.GetBytes(xml);
            OfficeXmlTree fragment = OfficeXmlTree.Parse(bytes, bytes.Length, namespaces);
            if (!fragment.IsElement(fragment.Root, WordXml.W, "p")) {
                throw new ArgumentException("The XML must have a WordprocessingML paragraph as its root element.", nameof(xml));
            }

            WordOwnedEdits.PrepareBodyEdit(model);
            var body = new OfficeXmlNode(model.Document, model.Body);
            OfficeXmlNode boundary = GetBodyInsertionBoundary(body);
            OfficeXmlNode inserted = body.InsertFragment(fragment, boundary, default);
            model.MarkChanged();
            // The owned model caches whether the body holds a field or content control; imported markup can add one.
            if (ContainsFieldOrContentControl(inserted)) model.NoteBodyFieldAdded();
            WordParagraph paragraph = WordParagraph.CreateOwned(this, inserted.Tree!, inserted.Node);
            paragraph.Parent = Sections.Count > 0 ? Sections[Sections.Count - 1] : null;
            InvalidateIdentifierState();
            return paragraph;
        }

        internal static bool ContainsFieldOrContentControl(OfficeXmlNode paragraph) =>
            paragraph.DescendantElements().Any(element => element.NamespaceId == W &&
                element.LocalName is "sdt" or "fldSimple" or "instrText" or "fldChar");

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
