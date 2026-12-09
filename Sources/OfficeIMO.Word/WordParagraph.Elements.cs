using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    /// <summary>
    /// The paragraph's elements as <see cref="OfficeXmlNode"/> handles in the document's own tree. Formatting members
    /// read and edit through these.
    /// </summary>
    public partial class WordParagraph {
        /// <summary>The paragraph element.</summary>
        internal OfficeXmlNode ParagraphNode =>
            OwnedModel != null ? new OfficeXmlNode(_ownedTree!, _ownedParagraphNode) : default;

        /// <summary>Whether the paragraph wraps a run.</summary>
        private bool HasRun => OwnedModel != null && _ownedRunNode != NoNode;

        /// <summary>The properties of the paragraph's own run, never a hyperlink's or a content control's.</summary>
        private OfficeXmlNode OwnRunPropertiesNode {
            get {
                return OwnedModel != null ? InlineRunNode.WChild("rPr") : default;
            }
        }

        /// <summary>The paragraph properties to read, or <see cref="OfficeXmlNode.None"/> when the paragraph has none.</summary>
        private OfficeXmlNode ParagraphPropertiesNode {
            get {
                return OwnedModel != null ? new OfficeXmlNode(_ownedTree!, _ownedParagraphNode).Child(W, "pPr") : default;
            }
        }

        /// <summary>The paragraph properties to edit, created as the paragraph's first child when missing.</summary>
        private OfficeXmlNode EditParagraphProperties() {
            WordPackageModel? model = OwnedModel;
            if (model == null) throw new ObjectDisposedException(nameof(WordDocument));
            OfficeXmlTree tree = _ownedTree!;
            WordOwnedEdits.PrepareBodyEdit(model);
            int properties = tree.GetOrInsertChild(_ownedParagraphNode, W, "pPr", WPView.Order);
            model.MarkChanged();
            var edited = new OfficeXmlNode(tree, properties);
            if (_document.RecordsRevisions) WordRevisionRecorder.RecordParagraphFormatting(_document, edited);
            return edited;
        }

        /// <summary>
        /// The run properties to read, those of the run this paragraph wraps, its hyperlink's run or its content
        /// control's first run, or <see cref="OfficeXmlNode.None"/> when there are none.
        /// </summary>
        internal OfficeXmlNode DirectRunPropertiesNode => RunPropertiesNode;

        private OfficeXmlNode RunPropertiesNode {
            get {
                return OwnedModel != null ? OwnedFormattingRun().WChild("rPr") : default;
            }
        }

        /// <summary>The run properties of the hyperlink's run, or of the paragraph's own run, ignoring a content control.</summary>
        private OfficeXmlNode RunPropertiesIgnoringContentControl {
            get {
                return OwnedModel != null ? OwnedFormattingRun(ignoreContentControl: true).WChild("rPr") : default;
            }
        }

        /// <summary>
        /// The run properties to edit, created as the run's first child when missing, along with the run itself. A
        /// hyperlink's run is used unless the paragraph wraps a content control, or always when
        /// <paramref name="hyperlinkInContentControl"/> is set.
        /// </summary>
        internal OfficeXmlNode EditRunProperties(bool hyperlinkInContentControl = false) {
            WordPackageModel? model = OwnedModel;
            if (model == null) throw new ObjectDisposedException(nameof(WordDocument));
            OfficeXmlTree tree = _ownedTree!;
            WordOwnedEdits.PrepareBodyEdit(model);
            OfficeXmlNode target = OwnedFormattingRun(hyperlinkInContentControl);
            bool newRun = target.IsNone;
            if (target.IsNone) {
                OfficeXmlNode control = OwnedControlContent;
                if (!control.IsNone && (!hyperlinkInContentControl || _ownedHyperlink.IsNone))
                    target = InsertBeforeTerminalExtension(control, control.CreateElement(W, "r"));
                else if (!_ownedHyperlink.IsNone)
                    target = GetOrAddHyperlinkRun();
                else if (_ownedRunNode == NoNode && OwnedSimpleField is { IsNone: false } simple)
                    target = InsertBeforeTerminalExtension(simple, simple.CreateElement(W, "r"));
            }
            int run = target.IsNone ? EnsureOwnedRun(tree) : target.Node;
            int properties = tree.FindChild(run, W, "rPr");
            if (properties == NoNode) {
                properties = tree.CreateElement(W, "rPr");
                tree.InsertBefore(run, properties, tree.FirstChildOf(run));
            }
            model.MarkChanged();
            var edited = new OfficeXmlNode(tree, properties);
            if (!newRun && _document.RecordsRevisions) WordRevisionRecorder.RecordRunFormatting(_document, edited);
            return edited;
        }

        internal OfficeXmlNode InlineRunNode => OwnedModel != null
            ? new OfficeXmlNode(_ownedTree!, _ownedRunNode) : default;

        /// <summary>Ensures the paragraph has a run where the current wrapper expects one.</summary>
        private void EnsureInlineRun() {
            if (OwnedModel is not { } model) throw new ObjectDisposedException(nameof(WordDocument));
            if (_ownedRunNode != NoNode) return;

            WordOwnedEdits.PrepareBodyEdit(model);
            OfficeXmlNode paragraph = new OfficeXmlNode(_ownedTree!, _ownedParagraphNode);
            _ownedRunNode = InsertBeforeTerminalExtension(paragraph, paragraph.CreateElement(W, "r")).Node;
            model.MarkChanged();
        }

        /// <summary>Marks a mutation of this paragraph's active owned part.</summary>
        internal void MarkInlineEdit(OfficeXmlNode node) {
            if (node.Tree != null && ReferenceEquals(node.Tree, _ownedTree) && OwnedModel is { } model) {
                WordOwnedEdits.PrepareBodyEdit(model);
                model.MarkChanged();
            }
        }

        /// <summary>Appends content while keeping a terminal extension list last.</summary>
        internal static OfficeXmlNode InsertBeforeTerminalExtension(OfficeXmlNode parent, OfficeXmlNode child) {
            OfficeXmlNode last = parent.LastChild;
            return parent.InsertBefore(child, last.LocalName == "extLst" ? last : OfficeXmlNode.None);
        }
    }
}
