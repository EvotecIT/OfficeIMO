using OfficeIMO.Word.OpenXml;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Drawing;
using DocumentFormat.OpenXml.Wordprocessing;
using WordDrawing = DocumentFormat.OpenXml.Wordprocessing.Drawing;
using System.Text;
using Break = DocumentFormat.OpenXml.Wordprocessing.Break;
using Hyperlink = DocumentFormat.OpenXml.Wordprocessing.Hyperlink;
using OfficeMath = DocumentFormat.OpenXml.Math.OfficeMath;
using Ovml = DocumentFormat.OpenXml.Vml.Office;
using Paragraph = DocumentFormat.OpenXml.Wordprocessing.Paragraph;
using ParagraphProperties = DocumentFormat.OpenXml.Wordprocessing.ParagraphProperties;
using Run = DocumentFormat.OpenXml.Wordprocessing.Run;
using RunProperties = DocumentFormat.OpenXml.Wordprocessing.RunProperties;
using SdtContentPicture = DocumentFormat.OpenXml.Wordprocessing.SdtContentPicture;
using TabStop = DocumentFormat.OpenXml.Wordprocessing.TabStop;
using Text = DocumentFormat.OpenXml.Wordprocessing.Text;
using V = DocumentFormat.OpenXml.Vml;
using W15 = DocumentFormat.OpenXml.Office2013.Word;
using Wps = DocumentFormat.OpenXml.Office2010.Word.DrawingShape;

namespace OfficeIMO.Word {
    /// <summary>
    /// Represents a paragraph within a Word document.
    /// </summary>
    public partial class WordParagraph : WordElement {
        private OfficeXmlNode CurrentInlineRunNode => OfficeXmlNode.FromSdk(_run);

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
                : new WordParagraph(_document, (Paragraph)paragraph.SdkElement!, (Run)run.SdkElement!,
                    inheritParent ? Parent : null);

        internal static bool IsStoryParagraph(OfficeXmlNode node) {
            if (!node.Is(W, "p")) return false;
            if (node.IsSdk) return node.SdkElement is Paragraph;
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
                : run.IsNone
                    ? new WordParagraph(document, (Paragraph)paragraph.SdkElement!)
                    : new WordParagraph(document, (Paragraph)paragraph.SdkElement!, (Run)run.SdkElement!);

        private OfficeXmlNode _ownedHyperlink;

        internal OfficeXmlNode InlineHyperlinkNode => OwnedModel != null ? _ownedHyperlink : OfficeXmlNode.FromSdk(_hyperlink);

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
            if (OwnedModel != null) _ownedHyperlink = hyperlink;
            else _hyperlink = hyperlink.SdkElement as Hyperlink;
        }

        internal static WordParagraph WrapHyperlink(WordDocument document, OfficeXmlNode paragraph, OfficeXmlNode hyperlink,
            OfficeXmlNode run = default) {
            if (paragraph.Tree != null) {
                WordParagraph view = Wrap(document, paragraph, run);
                view._ownedHyperlink = hyperlink;
                return view;
            }
            if (run.IsNone) return new WordParagraph(document, (Paragraph)paragraph.SdkElement!, (Hyperlink)hyperlink.SdkElement!);
            WordParagraph result = Wrap(document, paragraph, run);
            result._hyperlink = (Hyperlink)hyperlink.SdkElement!;
            return result;
        }

        internal static WordParagraph WrapEquation(WordDocument document, OfficeXmlNode paragraph, OfficeXmlNode equation) =>
            paragraph.Tree is { } tree
                ? CreateOwnedEquation(document, tree, paragraph.Node, equation.Node)
                : equation.SdkElement is OfficeMath math
                    ? new WordParagraph(document, (Paragraph)paragraph.SdkElement!, math)
                    : new WordParagraph(document, (Paragraph)paragraph.SdkElement!,
                        (DocumentFormat.OpenXml.Math.Paragraph)equation.SdkElement!);

        private WordEquation WrapInlineEquation(OfficeXmlNode paragraph, OfficeXmlNode equation) =>
            new WordEquation(WrapEquation(_document, paragraph, equation), equation);

        internal WordDocument _document = null!;
        private Paragraph? _paragraphValue;

        /// <summary>The paragraph element. A paragraph read without the SDK resolves it here, opening the SDK package.</summary>
        internal Paragraph _paragraph {
            get {
                if (_ownedTree != null) ResolveOwnedToSdk();
                return _paragraphValue!;
            }
            set => _paragraphValue = value;
        }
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
            if (_document != null && _paragraph != null) {
                _parentElement = ResolveParent(_document, _paragraph);
            } else {
                _parentElement = null;
            }

            _parentEvaluated = true;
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
                var test = _paragraph.Parent;
                if (test == null) {
                    throw new InvalidOperationException($"Paragraph with text '{Text}' has no parent.");
                }
                if (test is Body) {
                    return "body";
                }
                if (test is Header) {
                    return "header";
                }
                if (test is Footer) {
                    return "footer";
                }
                var parent = test;
                while (!(parent is Header) && !(parent is Footer) && !(parent is Body)) {
                    parent = parent.Parent;
                    if (parent == null) {
                        throw new InvalidOperationException($"Unsupported parent chain for paragraph with text '{Text}'.");
                    }
                }
                if (parent is Body) {
                    return "body";
                }
                if (parent is Footer) {
                    return "footer";
                }
                if (parent is Header) {
                    return "header";
                }
                throw new InvalidOperationException($"Unsupported parent chain for paragraph with text '{Text}'.");
            }
        }

        /// <summary>
        /// Gets a value indicating whether this run is the last run within its parent container.
        /// </summary>
        public bool IsLastRun {
            get {
                if (_run is not null) {
                    var parent = _run.Parent;
                    if (parent != null) {
                        var runs = parent.ChildElements.OfType<Run>();
                        return runs.LastOrDefault() == _run;
                    }
                }
                return false;
            }
        }

        /// <summary>
        /// Gets a value indicating whether this run is the first run within its parent container.
        /// </summary>
        public bool IsFirstRun {
            get {
                if (_run is not null) {
                    var parent = _run.Parent;
                    if (parent != null) {
                        var runs = parent.ChildElements.OfType<Run>();
                        return runs.FirstOrDefault() == _run;
                    }
                }
                return false;
            }
        }

        internal RunProperties? _runProperties {
            get {
                if (_run is not null) {
                    // GetFirstChild instead of the typed getter, which allocates on every read.
                    return _run.GetFirstChild<RunProperties>();
                }

                return null;
            }
            set {
                if (_run != null) {
                    _run.RunProperties = value;
                }
            }
        }

        internal Text? _text {
            get {
                if (_run != null) {
                    return _run.GetFirstChild<Text>();
                }

                return null;
            }
        }
        private Run? _runValue;

        internal Run? _run {
            get {
                if (_ownedTree != null) ResolveOwnedToSdk();
                return _runValue;
            }
            set => _runValue = value;
        }

        internal OfficeXmlNode VisibleRunNode;
        internal IReadOnlyList<OfficeXmlNode>? VisibleRunSourceChildren;

        internal ParagraphProperties? _paragraphProperties {
            get {
                // GetFirstChild instead of the typed getter, which allocates on every read.
                return _paragraph?.GetFirstChild<ParagraphProperties>();
            }
        }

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
                string? styleId = _paragraphProperties?.GetFirstChild<ParagraphStyleId>()?.Val?.Value;
                if (styleId == null) return null;
                return WordParagraphStyle.GetStyle(_document?.GetBuiltInStyleId(styleId) ?? styleId);
            }
            set {
                if (_ownedTree != null && TrySetOwnedStyle(value)) return;
                if (value != null) {
                    string styleId = _document?.UseBuiltInStyle(value.Value.ToStringStyle()) ?? value.Value.ToStringStyle();
                    if (_paragraphProperties == null) {
                        _paragraph.ParagraphProperties = new ParagraphProperties();
                    }
                    var paragraphProperties = _paragraphProperties;
                    if (paragraphProperties != null) {
                        if (paragraphProperties.ParagraphStyleId == null) {
                            paragraphProperties.ParagraphStyleId = new ParagraphStyleId();
                        }
                        paragraphProperties.ParagraphStyleId.Val = styleId;
                        if (value.Value >= WordParagraphStyles.Heading1 && value.Value <= WordParagraphStyles.Heading9) {
                            _document?.HeadingModified();
                        }
                    }
                }
            }
        }


        internal WordList? _list;
        internal List<Run>? _runs;
        internal Hyperlink? _hyperlink;

        private BookmarkStart? _bookmarkStartValue;

        internal BookmarkStart? _bookmarkStart {
            get {
                if (_ownedTree != null) ResolveOwnedToSdk();
                return _bookmarkStartValue;
            }
            set => _bookmarkStartValue = value;
        }

        /// <summary>
        /// Finds this paragraph's elements in the SDK package of its document, opening the package when it is still
        /// held by the owned layer. Positions in the owned tree map one to one onto the SDK tree built from it.
        /// </summary>
        private void ResolveOwnedToSdk() {
            OfficeIMO.Core.Internal.OpenXml.OfficeXmlTree? tree = _ownedTree;
            if (tree == null) return;
            if (_document.IsDisposed && _document.FindSdkWordNodeMap(tree) == null) {
                // A disposed document opens an SDK package over the copy it kept, as its paragraphs used to keep theirs.
                if (!TryRebindToDisposedCopy()) throw new ObjectDisposedException(nameof(WordDocument));
                _document.OpenSdkPackageAfterDispose();
                tree = _ownedTree!;
            } else {
                _document.OpenSdkPackage(null);
            }
            int paragraphNode = _ownedParagraphNode, runNode = _ownedRunNode, bookmarkNode = _ownedBookmarkNode;
            if (_document.FindSdkWordNodeMap(tree) is not { } elements) {
                throw new InvalidOperationException("The paragraph is no longer part of the document.");
            }
            _ownedTree = null;
            _paragraphValue = Element(elements, paragraphNode) as Paragraph
                ?? throw new InvalidOperationException("The paragraph is no longer part of the document.");
            _runValue = Element(elements, runNode) as Run;
            _bookmarkStartValue = Element(elements, bookmarkNode) as BookmarkStart;
            if (_authoredField != null) UpdateAuthoredSdkField(_authoredField);

            static object? Element(object?[] elements, int node) =>
                node >= 0 && node < elements.Length ? elements[node] : null;
        }
        internal readonly OfficeMath? _officeMath;
        internal SdtRun? _stdRun => InlineControl.SdkElement as SdtRun;
        internal readonly DocumentFormat.OpenXml.Math.Paragraph? _mathParagraph;





        /// <summary>
        /// Initializes a new paragraph.
        /// </summary>
        /// <param name="document">Parent document.</param>
        /// <param name="newParagraph">Create a new paragraph element.</param>
        /// <param name="newRun">Create a new run inside the paragraph.</param>
        public WordParagraph(WordDocument? document = null, bool newParagraph = true, bool newRun = true) {
            this._document = document!;

            if (newParagraph) {
                this._paragraph = new Paragraph();
                this._paragraph.AppendChild(new ParagraphProperties());

                if (newRun) {
                    this._run = new Run();
                    this._paragraph.AppendChild(_run);
                }
            }

            InvalidateParent();
        }

        internal WordParagraph(WordDocument document, Paragraph paragraph, bool newRun = true) {
            this._document = document;
            this._paragraph = paragraph;

            if (newRun) {
                this._run = new Run();
                this._paragraph.AppendChild(_run);
            }

            InvalidateParent();
        }

        /// <summary>
        /// Wraps an existing paragraph from the document.
        /// </summary>
        /// <param name="document">Parent document.</param>
        /// <param name="paragraph">Paragraph to wrap.</param>
        internal WordParagraph(WordDocument document, Paragraph paragraph) {
            this._document = document;
            this._paragraph = paragraph;
            InvalidateParent();
        }

        /// <summary>
        /// Wraps an existing paragraph and run from the document.
        /// </summary>
        /// <param name="document">Parent document.</param>
        /// <param name="paragraph">Paragraph to wrap.</param>
        /// <param name="run">Run within the paragraph.</param>
        internal WordParagraph(WordDocument document, Paragraph paragraph, Run run) {
            _document = document;
            _paragraph = paragraph;
            _run = run;
            InvalidateParent();
        }

        internal WordParagraph(WordDocument document, Paragraph paragraph, Run run, object? parent) {
            _document = document;
            _paragraph = paragraph;
            _run = run;
            Parent = parent;
        }

        internal WordParagraph(WordDocument document, Paragraph paragraph, Hyperlink hyperlink) {
            _document = document;
            _paragraph = paragraph;
            _hyperlink = hyperlink;

            //this.Hyperlink = new WordHyperLink(document, paragraph, hyperlink);
            InvalidateParent();
        }

        internal WordParagraph(WordDocument document, Paragraph paragraph, List<Run> runs) {
            _document = document;
            _paragraph = paragraph;
            _runs = runs;
            //this.Field = new WordField(document, paragraph, runs);
            InvalidateParent();
        }

        internal WordParagraph(WordDocument document, Paragraph paragraph, SimpleField simpleField) {
            _document = document;
            _paragraph = paragraph;

            _simpleField = simpleField;

            //  this.Field = new WordField(document, paragraph, simpleField);
            InvalidateParent();
        }

        internal WordParagraph(WordDocument document, Paragraph paragraph, BookmarkStart bookmarkStart) {
            _document = document;
            _paragraph = paragraph;

            _bookmarkStart = bookmarkStart;

            // this.Bookmark = new WordBookmark(document, paragraph, bookmarkStart);
            InvalidateParent();
        }

        internal WordParagraph(WordDocument document, Paragraph paragraph, DocumentFormat.OpenXml.Math.OfficeMath officeMath) {
            _document = document;
            _paragraph = paragraph;

            _officeMath = officeMath;

            //this.Equation = new WordEquation(document, paragraph, officeMath);
            InvalidateParent();
        }

        internal WordParagraph(WordDocument document, Paragraph paragraph, SdtRun stdRun) {
            _document = document;
            _paragraph = paragraph;
            InlineControl = OfficeXmlNode.FromSdk(stdRun);
            //this.StructuredDocumentTag = new WordStructuredDocumentTag(document, paragraph, stdRun);
            InvalidateParent();
        }

        internal WordParagraph(WordDocument document, Paragraph paragraph, DocumentFormat.OpenXml.Math.Paragraph mathParagraph) {
            _document = document;
            _paragraph = paragraph;
            _mathParagraph = mathParagraph;
            //  this.Equation = new WordEquation(document, paragraph, mathParagraph);
            InvalidateParent();
        }

    }
}
