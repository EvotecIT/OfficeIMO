using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    /// <summary>Represents a picture content control within a paragraph.</summary>
    [PowerForge.Fluent.Fluent]
    public sealed class WordPictureControl : WordElement {
        private readonly WordParagraph _paragraph;
        private readonly OfficeXmlNode _node;
        internal OfficeXmlNode Node => _paragraph._document.ReadRetainedNode(_node);
        private OfficeXmlNode Content => Node.WChild("sdtContent");

        internal WordPictureControl(WordParagraph paragraph, OfficeXmlNode node) {
            _paragraph = paragraph;
            _node = _paragraph._document.TrackRetainedNode(node);
        }

        /// <summary>Gets the ordinary text of this control, if present.</summary>
        public string? Text => WordStructuredDocumentTag.ReadText(Node);

        /// <summary>Gets the alias associated with this picture control.</summary>
        public string? Alias => WordStructuredDocumentTag.ReadAlias(Node);

        /// <summary>Gets or sets the tag of the picture control.</summary>
        public string? Tag {
            get => WordStructuredDocumentTag.ReadTag(Node);
            set => WordStructuredDocumentTag.WriteTag(_paragraph._document, Node, value);
        }

        /// <summary>Gets the image currently contained by the picture content control.</summary>
        public WordImage? Image {
            get {
                OfficeXmlNode paragraph = _paragraph.ParagraphNode;
                var visibility = WordComplexFieldRunVisibility.ForParagraph(paragraph);
                foreach (OfficeXmlNode run in WordFieldInventory.EnumerateFieldContent(paragraph)) {
                    if (!run.Is(WordXml.W, "r") || run.AncestorOrSelf(WordXml.W, "p") != paragraph) continue;
                    OfficeXmlNode visible = visibility.GetVisibleRun(run, out var children);
                    if (visible.IsNone || run.AncestorOrSelf(WordXml.W, "sdt") != Node) continue;
                    foreach (OfficeXmlNode child in children ?? (IEnumerable<OfficeXmlNode>)run.Elements()) {
                        if (TryWrapDrawing(child, run) is { } direct) return direct;
                        foreach (OfficeXmlNode nested in WordFieldInventory.EnumerateFieldContent(child)) {
                            if (TryWrapDrawing(nested, run) is { } drawing) return drawing;
                        }
                    }
                }
                return null;

                WordImage? TryWrapDrawing(OfficeXmlNode node, OfficeXmlNode run) => node.Is(WordXml.W, "drawing") && WordImage.ContainsPicture(node)
                    ? new WordImage(WordParagraph.Wrap(_paragraph._document, paragraph, run), node) : null;
            }
        }

        /// <summary>Replaces the picture content-control image with the image at the supplied path.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal void SetImage(string path, OfficeLength? width = null, OfficeLength? height = null) {
            if (string.IsNullOrWhiteSpace(path)) throw new ArgumentNullException(nameof(path));
            using Stream stream = File.OpenRead(path);
            SetImage(stream, Path.GetFileName(path), width, height);
        }

        /// <summary>Replaces the picture content-control image using the supplied stream.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal void SetImage(Stream imageStream, string fileName, OfficeLength? width = null, OfficeLength? height = null) {
            ArgumentNullException.ThrowIfNull(imageStream);
            if (string.IsNullOrWhiteSpace(fileName)) throw new ArgumentNullException(nameof(fileName));
            OfficeXmlNode paragraph = _paragraph.ParagraphNode;
            OfficeXmlNode replacementRun = paragraph.CreateElement(WordXml.W, "r");
            WordParagraph.Wrap(_paragraph._document, paragraph, replacementRun).AddImage(imageStream, width, height, new WordImageOptions { FileName = fileName });
            OfficeXmlNode content = Content;
            if (content.IsNone) content = WordParagraph.InsertBeforeTerminalExtension(Node, Node.CreateElement(WordXml.W, "sdtContent"));
            OfficeXmlNode[] previous = content.Elements().Where(child => child.LocalName != "extLst").ToArray();
            WordParagraph.InsertBeforeTerminalExtension(content, replacementRun);
            foreach (OfficeXmlNode child in previous) {
                if (child.Is(WordXml.Mc, "AlternateContent")) RemoveAlternatePictures(child);
                else _paragraph._document.RemoveContentWithOwnedParts(child);
            }
            _paragraph.MarkInlineEdit(Node);
        }

        private void RemoveAlternatePictures(OfficeXmlNode alternate) {
            OfficeXmlNode control = Node;
            OfficeXmlNode paragraph = control.Ancestor(WordXml.W, "p");
            foreach (OfficeXmlNode image in alternate.DescendantElements().Where(node =>
                (node.Is(WordXml.W, "drawing") && WordImage.ContainsPicture(node) || node.Is(WordXml.V, "imagedata")) &&
                node.Ancestor(WordXml.W, "sdt") == control && node.Ancestor(WordXml.W, "p") == paragraph).ToList()) {
                OfficeXmlNode occurrence = image;
                OfficeXmlNode parent = occurrence.Parent;
                if (image.Is(WordXml.V, "imagedata") && parent.Is(WordXml.V, "shape") &&
                    !parent.Elements().Any(child => child != image)) {
                    occurrence = parent;
                    parent = occurrence.Parent;
                }
                _paragraph._document.RemoveContentWithOwnedParts(occurrence);
                if (parent.Is(WordXml.W, "pict") && !parent.FirstChild.Exists) {
                    OfficeXmlNode pict = parent;
                    parent = pict.Parent;
                    pict.Remove();
                }
                if (parent.Is(WordXml.W, "r") && !parent.Elements().Any(child => !child.Is(WordXml.W, "rPr"))) parent.Remove();
            }
            if (alternate.Elements().All(branch => !branch.FirstChild.Exists)) alternate.Remove();
        }

        /// <summary>Extracts the image or external link as a form-map value.</summary>
        public WordContentControlPictureValue? ExtractValue() {
            WordImage? image = Image;
            if (image == null) return null;
            return image.IsExternal
                ? WordContentControlPictureValue.FromExternalImage(image.ExternalUri, image.FileName, image.ExternalRelationshipId)
                : WordContentControlPictureValue.FromBytes(image.ToBytes(), image.FileName ?? "image.bin");
        }

        /// <summary>Removes the picture control from the paragraph.</summary>
        public void Remove() {
            Node.Remove();
            _paragraph.MarkInlineEdit(Node);
        }
    }
}
