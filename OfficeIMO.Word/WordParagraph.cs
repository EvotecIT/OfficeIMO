using OfficeIMO.Word.OpenXml;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Word {
    /// <summary>
    /// Represents a paragraph within a Word document.
    /// </summary>
    public partial class WordParagraph : WordElement {
        // The run held by the SDK package, opening it for a paragraph read without it.
        private OfficeXmlNode SdkInlineRunNode => OfficeXmlNode.FromSdk(SdkRunElement);

        private OfficeXmlNode CurrentInlineRunNode => SdkInlineRunNode;

        private OfficeXmlNode FindInlineBreak(OfficeXmlNode run) {
            if (VisibleRunSourceChildren is { } sourceChildren) {
                foreach (OfficeXmlNode child in sourceChildren) {
                    if (child.Is(W, "br")) return child;
                }
                return default;
            }
            return run.Child(W, "br");
        }

        private WordParagraph WrapInlineRun(OfficeXmlNode paragraph, OfficeXmlNode run, bool inheritParent) =>
            paragraph.Tree is { } tree
                ? CreateOwned(_document, tree, paragraph.Node, run.Node)
                : SdkWrap(_document, paragraph.SdkElement!, run.SdkElement!, inheritParent ? Parent : null);

        internal static bool IsStoryParagraph(OfficeXmlNode node) {
            if (!node.Is(W, "p")) return false;
            if (node.IsSdk) return IsSdkParagraph(node.SdkElement);
            OfficeXmlNode parent = node.Parent;
            while (parent.NamespaceId == OfficeXmlNamespaces.MarkupCompatibility &&
                parent.LocalName is "Choice" or "Fallback" or "AlternateContent") parent = parent.Parent;
            return parent.NamespaceId == W &&
                parent.LocalName is "body" or "hdr" or "ftr" or "tc" or "txbxContent" or "footnote" or "endnote" or "comment" or
                    "sdtContent" or "customXml";
        }

        internal static WordParagraph Wrap(WordDocument document, OfficeXmlNode paragraph, OfficeXmlNode run = default) =>
            paragraph.Tree is { } tree
                ? CreateOwned(document, tree, paragraph.Node, run.IsNone ? OfficeXmlTree.NoNode : run.Node)
                : SdkWrap(document, paragraph.SdkElement!, run.SdkElement);

        private OfficeXmlNode _ownedHyperlink;

        internal OfficeXmlNode InlineHyperlinkNode => !_ownedHyperlink.IsNone
            ? _document.ReadRetainedNode(_ownedHyperlink) : OfficeXmlNode.FromSdk(SdkHyperlinkElement);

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
            return !_ownedHyperlink.IsNone ? OwnedHyperlinkRun : new OfficeXmlNode(_ownedTree!, _ownedRunNode);
        }

        private OfficeXmlNode GetOrAddHyperlinkRun() {
            OfficeXmlNode existing = OwnedHyperlinkRun;
            return existing.IsNone ? InsertBeforeTerminalExtension(_ownedHyperlink, _ownedHyperlink.CreateElement(W, "r")) : existing;
        }

        internal void SetInlineHyperlink(OfficeXmlNode hyperlink) {
            if (OwnedModel != null) _ownedHyperlink = _document.TrackRetainedNode(hyperlink);
            else SdkHyperlinkElement = hyperlink.SdkElement;
        }

        internal static WordParagraph WrapHyperlink(WordDocument document, OfficeXmlNode paragraph, OfficeXmlNode hyperlink,
            OfficeXmlNode run = default) {
            if (paragraph.Tree != null) {
                WordParagraph view = Wrap(document, paragraph, run);
                view._ownedHyperlink = document.TrackRetainedNode(hyperlink);
                return view;
            }
            if (run.IsNone) return SdkWrapHyperlink(document, paragraph.SdkElement!, hyperlink.SdkElement!);
            WordParagraph result = Wrap(document, paragraph, run);
            result.SdkHyperlinkElement = hyperlink.SdkElement!;
            return result;
        }

        internal static WordParagraph WrapEquation(WordDocument document, OfficeXmlNode paragraph, OfficeXmlNode equation) =>
            paragraph.Tree is { } tree
                ? CreateOwnedEquation(document, tree, paragraph.Node, equation.Node)
                : SdkWrapEquation(document, paragraph.SdkElement!, equation.SdkElement!);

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
            if (paragraph.IsSdk) SdkBindElements(paragraph.SdkElement, run.SdkElement, null);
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
                if (_ownedTree != null && TryGetOwnedStyle(out WordParagraphStyles? ownedStyle)) return ownedStyle;
                string? styleId = OfficeXmlNode.FromSdk(SdkParagraphPropertiesElement).ModelChild("pStyle").Attribute(W, "val");
                if (styleId == null) return null;
                return WordParagraphStyle.GetStyle(_document?.GetBuiltInStyleId(styleId) ?? styleId);
            }
            set {
                if (_ownedTree != null && TrySetOwnedStyle(value)) return;
                if (value != null) {
                    string styleId = _document?.UseBuiltInStyle(value.Value.ToStringStyle()) ?? value.Value.ToStringStyle();
                    OfficeXmlNode paragraphProperties = OfficeXmlNode.FromSdk(SdkEditParagraphPropertiesElement());
                    paragraphProperties.GetOrAddChild(W, "pStyle", WPPrView.Order).SetAttribute(W, "val", styleId);
                    if (value.Value >= WordParagraphStyles.Heading1 && value.Value <= WordParagraphStyles.Heading9) {
                        _document?.HeadingModified();
                    }
                }
            }
        }


        internal WordList? _list;
        /// <summary>
        /// Finds this paragraph's elements in the SDK package of its document, opening the package when it is still
        /// held by the owned layer. Positions in the owned tree map one to one onto the SDK tree built from it.
        /// </summary>
        private void ResolveOwnedToSdk() {
            if (_document._movedNodes != null) FollowMovedNodes();
            OfficeIMO.Core.Internal.OpenXml.OfficeXmlTree? tree = _ownedTree;
            if (tree == null) return;
            if (_document.IsDisposed && _document.FindSdkWordNodeMap(tree) == null) {
                // A disposed document opens an SDK package over the copy it kept, as its paragraphs used to keep theirs.
                if (!TryRebindToDisposedCopy()) throw new ObjectDisposedException(nameof(WordDocument));
                _document.OpenSdkPackageAfterDispose();
                tree = _ownedTree!;
            } else {
                _document.OpenSdkPackage(null);
                // A paragraph that was still detached became an SDK paragraph when the package opened.
                if (_ownedTree == null) return;
            }
            int paragraphNode = _ownedParagraphNode, runNode = _ownedRunNode, bookmarkNode = _ownedBookmarkNode;
            if (_document.FindSdkWordNodeMap(tree) is not { } elements) {
                throw new InvalidOperationException("The paragraph is no longer part of the document.");
            }
            _ownedTree = null;
            if (!SdkBindElements(Element(elements, paragraphNode), Element(elements, runNode), Element(elements, bookmarkNode), runNode != NoNode)) {
                throw new InvalidOperationException("The paragraph is no longer part of the document.");
            }
            if (_authoredField != null) UpdateAuthoredSdkField(_authoredField);

            static object? Element(object?[] elements, int node) =>
                node >= 0 && node < elements.Length ? elements[node] : null;
        }
    }
}
