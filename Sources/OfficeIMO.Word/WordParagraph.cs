using OfficeIMO.Word.OpenXml;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Word {
    /// <summary>
    /// Represents a paragraph within a Word document.
    /// </summary>
    public sealed partial class WordParagraph : WordElement {
        private OfficeXmlNode FindInlineBreak(OfficeXmlNode run) {
            if (VisibleRunSourceChildren is { } sourceChildren) {
                foreach (OfficeXmlNode child in sourceChildren) {
                    if (child.Is(W, "br")) return child;
                }
                return default;
            }
            return run.Child(W, "br");
        }

        private WordParagraph WrapInlineRun(OfficeXmlNode paragraph, OfficeXmlNode run) =>
            CreateOwned(_document, paragraph.Tree ?? throw new ObjectDisposedException(nameof(WordDocument)), paragraph.Node, run.Node);

        internal static bool IsStoryParagraph(OfficeXmlNode node) {
            if (!node.Is(W, "p")) return false;
            OfficeXmlNode parent = node.Parent;
            while (parent.NamespaceId == OfficeXmlNamespaces.MarkupCompatibility &&
                parent.LocalName is "Choice" or "Fallback" or "AlternateContent") parent = parent.Parent;
            return parent.NamespaceId == W &&
                parent.LocalName is "body" or "hdr" or "ftr" or "tc" or "txbxContent" or "footnote" or "endnote" or "comment" or
                    "sdtContent" or "customXml";
        }

        internal static WordParagraph Wrap(WordDocument document, OfficeXmlNode paragraph, OfficeXmlNode run = default) =>
            CreateOwned(document, paragraph.Tree ?? throw new ArgumentException("The paragraph has no element.", nameof(paragraph)),
                paragraph.Node, run.IsNone ? OfficeXmlTree.NoNode : run.Node);

        private OfficeXmlNode _ownedHyperlink;

        internal OfficeXmlNode InlineHyperlinkNode => !_ownedHyperlink.IsNone
            ? _document.ReadRetainedNode(_ownedHyperlink) : default;

        private OfficeXmlNode OwnedHyperlinkRun {
            get {
                if (_ownedHyperlink.IsNone) return default;
                var current = new OfficeXmlNode(_ownedTree!, _ownedRunNode);
                return !current.IsNone && current.AncestorOrSelf(W, "hyperlink") == _ownedHyperlink
                    ? current : _ownedHyperlink.ContentDescendants(W, "r").FirstOrDefault();
            }
        }

        private OfficeXmlNode OwnedControlContent => InlineControl.WChild("sdtContent");

        private OfficeXmlNode OwnedFormattingRun(bool hyperlinkInContentControl = false, bool ignoreContentControl = false) {
            OfficeXmlNode control = OwnedControlContent;
            bool useControl = !ignoreContentControl && !control.IsNone && (!hyperlinkInContentControl || _ownedHyperlink.IsNone);
            if (useControl) return control.ContentDescendants(W, "r").FirstOrDefault();
            if (!_ownedHyperlink.IsNone) return OwnedHyperlinkRun;
            // A paragraph that holds only a simple field formats the field's result run.
            if (_ownedRunNode == NoNode && OwnedSimpleField is { IsNone: false } simple) return simple.Child(W, "r");
            return new OfficeXmlNode(_ownedTree!, _ownedRunNode);
        }

        private OfficeXmlNode OwnedSimpleField => _authoredField?.SimpleFieldNode is { Exists: true } simple
            && simple.Tree == _ownedTree && simple.Parent.Node == _ownedParagraphNode ? simple : default;

        private OfficeXmlNode GetOrAddHyperlinkRun() {
            OfficeXmlNode existing = OwnedHyperlinkRun;
            return existing.IsNone ? InsertBeforeTerminalExtension(_ownedHyperlink, _ownedHyperlink.CreateElement(W, "r")) : existing;
        }

        internal void SetInlineHyperlink(OfficeXmlNode hyperlink) => _ownedHyperlink = _document.TrackRetainedNode(hyperlink);

        internal static WordParagraph WrapHyperlink(WordDocument document, OfficeXmlNode paragraph, OfficeXmlNode hyperlink,
            OfficeXmlNode run = default) {
            WordParagraph view = Wrap(document, paragraph, run);
            view._ownedHyperlink = document.TrackRetainedNode(hyperlink);
            return view;
        }

        internal static WordParagraph WrapEquation(WordDocument document, OfficeXmlNode paragraph, OfficeXmlNode equation) =>
            CreateOwnedEquation(document, paragraph.Tree ?? throw new ArgumentException("The paragraph has no element.", nameof(paragraph)),
                paragraph.Node, equation.Node);

        private WordEquation WrapInlineEquation(OfficeXmlNode paragraph, OfficeXmlNode equation) =>
            new WordEquation(WrapEquation(_document, paragraph, equation), equation);

        internal WordDocument _document = null!;
        private object? _parentElement;
        private bool _parentEvaluated;

        /// <summary>
        /// Gets the parent object that owns this paragraph (for example a table cell, header, footer or section).
        /// </summary>
        public object? Parent {
            get {
                if (!_parentEvaluated) {
                    RefreshParent();
                }

                return _parentElement;
            }
            internal set {
                _parentElement = value;
                _parentEvaluated = true;
            }
        }

        internal void RefreshParent() {
            if (OwnedModel != null && FindTextBox(_document, ParagraphNode) is { } textBox) {
                Parent = textBox;
                return;
            }
            if (TryResolveOwnedBodyParent(out WordSection? section)) {
                Parent = section;
                return;
            }
            OfficeXmlNode paragraph = _document != null ? ParagraphNode : default;
            _parentElement = paragraph.IsNone ? null : ResolveParent(_document!, paragraph);

            _parentEvaluated = true;
        }

        internal void RebindNoteContent(OfficeXmlNode paragraph, OfficeXmlNode run) {
            _ownedTree = paragraph.Tree;
            _ownedParagraphNode = paragraph.Node;
            _ownedRunNode = run.Node;
            _ownedBookmarkNode = NoNode;
            RefreshParent();
        }

        internal void InvalidateParent() {
            _parentElement = null;
            _parentEvaluated = false;
        }

        /// <summary>
        /// This allows to know where the paragraph is located. Useful for hyperlinks or other stuff.
        /// </summary>
        internal string TopParent {
            get {
                OfficeXmlNode parent = ParagraphNode.Parent;
                if (parent.IsNone) {
                    throw new InvalidOperationException($"Paragraph with text '{Text}' has no parent.");
                }
                for (; parent.Exists; parent = parent.Parent) {
                    if (parent.Is(W, "body")) return "body";
                    if (parent.Is(W, "hdr")) return "header";
                    if (parent.Is(W, "ftr")) return "footer";
                }
                throw new InvalidOperationException($"Unsupported parent chain for paragraph with text '{Text}'.");
            }
        }

        /// <summary>
        /// Gets a value indicating whether this run is the last run within its parent container.
        /// </summary>
        public bool IsLastRun => IsBoundaryRun(first: false);

        /// <summary>Gets a value indicating whether this run is the first run within its parent container.</summary>
        public bool IsFirstRun => IsBoundaryRun(first: true);

        private bool IsBoundaryRun(bool first) {
            OfficeXmlNode run = InlineRunNode;
            if (run.IsNone || run.Parent.IsNone) return false;
            OfficeXmlNode last = default;
            foreach (OfficeXmlNode sibling in run.Parent.Children(WordXml.W, "r")) {
                if (!sibling.IsModelElement()) continue;
                if (first) return sibling == run;
                last = sibling;
            }
            return last == run;
        }

        internal OfficeXmlNode VisibleRunNode;
        internal IReadOnlyList<OfficeXmlNode>? VisibleRunSourceChildren;

        /// <summary>
        /// Gets a value indicating whether this paragraph is part of a numbered or bulleted list.
        /// </summary>
        public bool IsListItem {
            get {
                return WordListNumberingResolver.TryResolve(this, out _);
            }
        }

        /// <summary>
        /// Gets or sets the indentation level for the paragraph when it belongs to a list.
        /// </summary>
        public int? ListItemLevel {
            get {
                return WordListNumberingResolver.TryResolve(this, out WordListNumberingResolver.ResolvedNumbering numbering)
                    ? numbering.Level
                    : null;
            }
            set {
                if (!value.HasValue) {
                    OfficeXmlNode level = ParagraphPropertiesNode.Child(W, "numPr").Child(W, "ilvl");
                    if (!level.IsNone) {
                        level.Remove();
                        MarkInlineEdit(level);
                    }
                    return;
                }
                if (!WordListNumberingResolver.TryResolve(this, out WordListNumberingResolver.ResolvedNumbering numbering)) return;

                OfficeXmlNode properties = EditParagraphProperties().GetOrAddChild(W, "numPr", WPPrView.Order);
                properties.GetOrPrependChild(W, "ilvl").SetAttribute(W, "val",
                    value.Value.ToString(System.Globalization.CultureInfo.InvariantCulture));
                OfficeXmlNode id = properties.Child(W, "numId");
                if (id.IsNone) id = InsertBeforeTerminalExtension(properties, properties.CreateElement(W, "numId"));
                id.SetAttribute(W, "val", numbering.NumberId.ToString(System.Globalization.CultureInfo.InvariantCulture));
            }
        }

        internal int? _listNumberId {
            get {
                return WordListNumberingResolver.TryResolve(this, out WordListNumberingResolver.ResolvedNumbering numbering)
                    ? numbering.NumberId
                    : null;
            }
        }

        /// <summary>
        /// Gets the list style when this paragraph is part of a list.
        /// </summary>
        public WordListStyle? GetListStyle() {
            if (!IsListItem) return null;

            int? numberId = _listNumberId;
            if (numberId == null || _document == null) return null;

            var list = _document.Lists.FirstOrDefault(l => l._numberId == numberId);
            return list?.Style;
        }

        /// <summary>
        /// Gets the list style when this paragraph is part of a list.
        /// </summary>
        public WordListStyle? ListStyle {
            get {
                return GetListStyle();
            }
        }


        /// <summary>
        /// Gets or sets the paragraph style. Updating this to a heading style will flag the document to update the table of contents on open.
        /// </summary>
        /// <remarks>
        /// Built-in styles are matched by their built-in name, so a localized template's <c>Titre1</c> reads as
        /// <see cref="WordParagraphStyles.Heading1"/>, and setting a built-in style reuses that definition instead of
        /// adding an English one.
        /// </remarks>
        public WordParagraphStyles? Style {
            get {
                return _ownedTree != null && TryGetOwnedStyle(out WordParagraphStyles? ownedStyle) ? ownedStyle : null;
            }
            set {
                if (_ownedTree != null && TrySetOwnedStyle(value)) return;
                throw new ObjectDisposedException(nameof(WordDocument));
            }
        }


        internal WordList? _list;
    }
}
