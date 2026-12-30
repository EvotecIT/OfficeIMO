using System.Globalization;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    /// <summary>
    /// A paragraph points at its elements in its document's tree, where its text and basic run formatting are read and
    /// written. A paragraph in a disposed document reads the copy of the package its document keeps; a paragraph that
    /// was never added to the document isn't in that copy, so it reads as empty.
    /// </summary>
    public partial class WordParagraph {
        private const int W = OfficeXmlNamespaces.WordprocessingML;
        private const int NoNode = OfficeXmlTree.NoNode;

        // The tree the paragraph's elements live in. A paragraph wraps its run, its bookmark, or neither; a bookmark
        // paragraph keeps its bookmark when text gives it a run.
        internal OfficeXmlTree? _ownedTree;
        // CreateOwned sets the nodes along with the tree; they're read only while the tree is set. They have no
        // initializers, which would run in every constructor.
        internal int _ownedParagraphNode;
        internal int _ownedRunNode;
        internal int _ownedBookmarkNode;

        /// <summary>
        /// Whether the handle was made for one run, as by <see cref="AddText"/>. The handle a new paragraph is returned as
        /// has its first run too, but stands for the paragraph.
        /// </summary>
        internal bool StandsForRun { get; private set; }

        internal WordParagraph AsWholeParagraph() {
            StandsForRun = false;
            return this;
        }

        /// <summary>
        /// Initializes a new paragraph.
        /// </summary>
        /// <param name="document">Parent document.</param>
        /// <param name="newParagraph">Create a new paragraph element.</param>
        /// <param name="newRun">Create a new run inside the paragraph.</param>
        public WordParagraph(WordDocument? document = null, bool newParagraph = true, bool newRun = true) {
            // A paragraph created without a document is held by a document of its own until it is added to one.
            if (newParagraph && document == null) document = WordDocument.CreateDetachedParagraphHost();
            _document = document!;
            if (newParagraph) {
                // A new paragraph starts as a detached element of its document's tree.
                WordPackageModel model = document!._ownedModel ?? throw new ObjectDisposedException(nameof(WordDocument));
                OfficeXmlTree tree = model.Document;
                int paragraph = tree.CreateElement(W, "p");
                tree.Append(paragraph, tree.CreateElement(W, "pPr"));
                int run = NoNode;
                if (newRun) tree.Append(paragraph, run = tree.CreateElement(W, "r"));
                _ownedTree = tree;
                _ownedParagraphNode = paragraph;
                _ownedRunNode = run;
                _ownedBookmarkNode = NoNode;
                model.ParagraphsHandedOut = true;
            }
            InvalidateParent();
        }

        internal static WordParagraph CreateOwned(WordDocument document, OfficeXmlTree tree, int paragraph,
            int run = NoNode, int bookmark = NoNode) {
            var wordParagraph = new WordParagraph(document, newParagraph: false, newRun: false) {
                _ownedTree = tree,
                _ownedParagraphNode = paragraph,
                _ownedRunNode = run,
                _ownedBookmarkNode = bookmark,
                StandsForRun = run != NoNode,
            };
            if (document._ownedModel is { } model) model.ParagraphsHandedOut = true;
            return wordParagraph;
        }

        /// <summary>Points the paragraph at the same elements in the copy of the package a disposed document keeps.</summary>
        private bool RebindOwned(WordPackageModel copy) {
            OfficeXmlTree source = _ownedTree!;
            OfficeXmlTree? target = _document.GetDisposedWordTree(copy, source);
            if (target == null) return false;
            if (ReferenceEquals(source, target)) return true;
            int paragraph = _document.DisposedCopyNode(source, _ownedParagraphNode);
            if (paragraph == NoNode) return false;
            int run = NoNode, bookmark = NoNode;
            if (_ownedRunNode != NoNode && (run = _document.DisposedCopyNode(source, _ownedRunNode)) == NoNode) return false;
            if (_ownedBookmarkNode != NoNode && (bookmark = _document.DisposedCopyNode(source, _ownedBookmarkNode)) == NoNode) return false;
            _ownedTree = target;
            _ownedParagraphNode = paragraph;
            _ownedRunNode = run;
            _ownedBookmarkNode = bookmark;
            return true;
        }

        /// <summary>
        /// The model this paragraph is read and edited through, or null when its tree isn't one the document holds. A
        /// paragraph of a disposed document reads a copy of the package as it was when the document was disposed.
        /// </summary>
        private WordPackageModel? OwnedModel {
            get {
                if (_document?._movedNodes != null) FollowMovedNodes();
                OfficeXmlTree? tree = _ownedTree;
                if (tree == null || _document == null) return null;
                WordPackageModel? model = _document._ownedModel;
                if (model != null) return model.IsDocumentParsed && _document.OwnsWordTree(model, tree) ? model : null;
                WordPackageModel? disposed = _document.DisposedReadModel;
                if (disposed == null) return null;
                if (ReferenceEquals(disposed.Document, tree) || RebindOwned(disposed)) return disposed;
                return null;
            }
        }

        /// <summary>
        /// Points the paragraph at the copy of its elements when they were attached in another tree, such as a paragraph
        /// created without a document and then added to one.
        /// </summary>
        internal void FollowMovedNodes() {
            while (_ownedTree is { } tree && _document?._movedNodes is { } moves &&
                moves.TryFollow(tree, _ownedParagraphNode, out WordMovedNodes.Destination destination)) {
                _ownedRunNode = _ownedRunNode == NoNode ? NoNode : moves.Map(tree, _ownedRunNode);
                _ownedBookmarkNode = _ownedBookmarkNode == NoNode ? NoNode : moves.Map(tree, _ownedBookmarkNode);
                _ownedParagraphNode = destination.Node;
                _ownedHyperlink = moves.Map(tree, _ownedHyperlink);
                _ownedEquation = moves.Map(tree, _ownedEquation);
                _inlineControl = moves.Map(tree, _inlineControl);
                VisibleRunNode = moves.Map(tree, VisibleRunNode);
                if (VisibleRunSourceChildren is { } children) VisibleRunSourceChildren = children.Select(child => moves.Map(tree, child)).ToList();
                _ownedTree = destination.Tree;
                _document = destination.Document;
                InvalidateParent();
            }
        }

        /// <summary>
        /// Inserts the paragraph, which nothing holds yet, under <paramref name="parent"/> before <paramref name="reference"/>.
        /// A paragraph detached in another tree, such as one created without a document or in the body's tree for a header,
        /// is copied into the parent's tree, and its wrappers follow the copy.
        /// </summary>
        internal OfficeXmlNode InsertDetached(WordDocument document, OfficeXmlNode parent, OfficeXmlNode reference) {
            OfficeXmlNode inserted = WordMovedNodes.Insert(_document ?? document, document, parent, ParagraphNode, reference);
            FollowMovedNodes();
            document._ownedModel?.MarkChanged();
            return inserted;
        }

        /// <summary>Takes the paragraph out of its parent, keeping it to attach again.</summary>
        internal void Detach() {
            OfficeXmlNode paragraph = ParagraphNode;
            if (paragraph.Parent.IsNone) return;
            MarkInlineEdit(paragraph);
            paragraph.Remove();
            InvalidateParent();
        }

        /// <summary>Whether the paragraph is an element of <paramref name="tree"/> that nothing holds yet.</summary>
        internal bool IsDetachedIn(OfficeXmlTree tree) =>
            ReferenceEquals(_ownedTree, tree) && tree.ParentOf(_ownedParagraphNode) == NoNode;

        /// <summary>Rebinds a paragraph of a disposed document to the copy its document keeps.</summary>
        internal bool TryRebindToDisposedCopy() => _ownedTree != null && _document?.DisposedReadModel is { } disposed
            && (ReferenceEquals(disposed.Document, _ownedTree) || RebindOwned(disposed));

        // ---- Text --------------------------------------------------------------------------------------------------

        private OfficeXmlNode _ownedEquation;

        internal static WordParagraph CreateOwnedEquation(WordDocument document, OfficeXmlTree tree, int paragraph, int equation) {
            WordParagraph view = CreateOwned(document, tree, paragraph);
            view._ownedEquation = document.TrackRetainedNode(new OfficeXmlNode(tree, equation));
            return view;
        }

        internal static WordParagraph CreateOwnedContentControl(WordDocument document, OfficeXmlTree tree, int paragraph, int control) =>
            WrapContentControl(document, new OfficeXmlNode(tree, paragraph), new OfficeXmlNode(tree, control));

        private int EnsureOwnedRun(OfficeXmlTree tree) {
            if (_ownedRunNode == NoNode) {
                int run = tree.CreateElement(W, "r");
                InsertBeforeTerminalExtension(new OfficeXmlNode(tree, _ownedParagraphNode), new OfficeXmlNode(tree, run));
                _ownedRunNode = run;
            }
            return _ownedRunNode;
        }

        /// <summary>Appends a run with <paramref name="text"/> for <see cref="AddText"/>.</summary>
        private WordParagraph? TryAddOwnedText(string text) {
            WordPackageModel? model = OwnedModel;
            if (model == null) return null;
            OfficeXmlTree tree = _ownedTree!;
            WordOwnedEdits.PrepareBodyEdit(model);
            bool record = _document.RecordsRevisions;
            if (text.IndexOf('\n') < 0) {
                int run = tree.CreateElement(W, "r");
                WordOwnedText.Write(tree, run, text);
                OfficeXmlNode added = InsertBeforeTerminalExtension(new OfficeXmlNode(tree, _ownedParagraphNode), new OfficeXmlNode(tree, run));
                MarkRightToLeftRun(added);
                if (record) WordRevisionRecorder.MarkInserted(_document, added);
                model.MarkChanged();
                return CreateOwned(_document, tree, _ownedParagraphNode, run);
            }
            // Lines become runs separated by text-wrapping breaks, each break in a run of its own.
            string[] lines = text.Split(new[] { "\r\n", "\n" }, StringSplitOptions.None);
            WordParagraph last = this;
            for (int index = 0; index < lines.Length; index++) {
                if (index > 0) {
                    int breakRun = tree.CreateElement(W, "r");
                    tree.Append(breakRun, tree.CreateElement(W, "br"));
                    OfficeXmlNode addedBreak = InsertBeforeTerminalExtension(new OfficeXmlNode(tree, _ownedParagraphNode), new OfficeXmlNode(tree, breakRun));
                    if (record) WordRevisionRecorder.MarkInserted(_document, addedBreak);
                    last = CreateOwned(_document, tree, _ownedParagraphNode, breakRun);
                }
                if (lines[index].Length > 0) {
                    int run = tree.CreateElement(W, "r");
                    WordOwnedText.Write(tree, run, lines[index]);
                    OfficeXmlNode added = InsertBeforeTerminalExtension(new OfficeXmlNode(tree, _ownedParagraphNode), new OfficeXmlNode(tree, run));
                    MarkRightToLeftRun(added);
                    if (record) WordRevisionRecorder.MarkInserted(_document, added);
                    last = CreateOwned(_document, tree, _ownedParagraphNode, run);
                }
            }
            model.MarkChanged();
            return last;
        }

        // ---- Paragraph properties ----------------------------------------------------------------------------------

        /// <summary>The paragraph properties when the paragraph is owned; <paramref name="properties"/> is NoNode when it has none.</summary>
        private bool TryGetOwnedParagraphProperties(out OfficeXmlTree tree, out int properties) {
            properties = NoNode;
            if (OwnedModel == null) {
                tree = null!;
                return false;
            }
            tree = _ownedTree!;
            properties = tree.FindChild(_ownedParagraphNode, W, "pPr");
            return true;
        }

        /// <summary>The paragraph properties to edit, created as the paragraph's first child when missing.</summary>
        private bool TryEditOwnedParagraphProperties(out OfficeXmlTree tree, out int properties) {
            properties = NoNode;
            WordPackageModel? model = OwnedModel;
            if (model == null) {
                tree = null!;
                return false;
            }
            tree = _ownedTree!;
            WordOwnedEdits.PrepareBodyEdit(model);
            properties = tree.GetOrInsertChild(_ownedParagraphNode, W, "pPr", WPView.Order);
            model.MarkChanged();
            if (_document.RecordsRevisions) WordRevisionRecorder.RecordParagraphFormatting(_document, new OfficeXmlNode(tree, properties));
            return true;
        }

        private bool TryGetOwnedStyleId(out string? styleId) {
            styleId = null;
            if (!TryGetOwnedParagraphProperties(out OfficeXmlTree tree, out int properties)) return false;
            if (properties == NoNode) return true;
            int style = tree.FindChild(properties, W, "pStyle");
            if (style != NoNode) styleId = tree.GetAttribute(style, W, "val");
            return true;
        }

        private bool TryGetOwnedStyle(out WordParagraphStyle? style) {
            style = null;
            if (!TryGetOwnedStyleId(out string? styleId)) return false;
            if (styleId != null) style = WordParagraphStyleIds.GetStyle(OwnedModel!.Styles.GetBuiltInStyleId(styleId) ?? styleId);
            return true;
        }

        /// <summary>
        /// Applies a built-in style and prepares any table-of-contents refresh on the owned package.
        /// </summary>
        private bool TrySetOwnedStyle(WordParagraphStyle? value) {
            WordPackageModel? model = OwnedModel;
            if (model == null) return false;
            ApplyParagraphStyleId(value.HasValue ? _document.UseBuiltInStyle(value.Value.ToStringStyle()) : null);
            return true;
        }

        private void ApplyParagraphStyleId(string? styleId) {
            if (styleId == null && ParagraphPropertiesNode.Child(W, "pStyle").IsNone) return;
            string? previous = StyleId;
            if (styleId == null) {
                SetParagraphToken("pStyle", null);
            } else {
                EditParagraphProperties().GetOrAddChild(W, "pStyle", WPPrView.Order).SetAttribute(W, "val", styleId);
            }

            if (OwnedModel is { } model && (IsHeadingStyle(previous) || IsHeadingStyle(styleId))
                && !_document.TryHeadingModifiedWithoutScan(model)) _document.HeadingModified();
        }

        private bool IsHeadingStyle(string? id) {
            if (string.IsNullOrEmpty(id)) return false;
            if (_document.GetHeadingLevel(id) != 0) return true;
            foreach (OfficeXmlNode style in WordStyleCatalog.For(_document).StyleChainNodes(id, "paragraph")) {
                int? level = style.Child(W, "pPr").Child(W, "outlineLvl").WInt32("val");
                if (level.HasValue) return level is >= 0 and <= 8;
            }
            return false;
        }

        // The paragraph formatting members in WordParagraph.ParagraphProperties.cs edit through these, on the paragraph
        // properties' element handle.

        private delegate bool TokenParser<TEnum>(string token, out TEnum value);

        /// <summary>A paragraph property's <c>w:val</c> token, mapped to its enumeration value; an unknown token throws.</summary>
        private TEnum? ParagraphTokenValue<TEnum>(string name, TokenParser<TEnum> parse) where TEnum : struct, Enum {
            string? token = WordXmlEdits.ChildValue(ParagraphPropertiesNode, name);
            return token == null ? null : WordXmlEdits.Token(parse(token, out TEnum value), value, token);
        }

        /// <summary>Replaces a paragraph property with one holding <paramref name="token"/>; null removes every such property.</summary>
        private void SetParagraphToken(string name, string? token) {
            if (token == null) {
                if (ParagraphPropertiesNode.Child(W, name).IsNone) return;
                EditParagraphProperties().RemoveChildren(W, name);
                return;
            }
            WordXmlEdits.ReplaceChild(EditParagraphProperties(), name, WPPrView.Order, token);
        }

        /// <summary>
        /// Reads a twips attribute of a paragraph property element, such as <c>w:ind/@w:left</c>: a value that doesn't
        /// parse as an integer reads as no value.
        /// </summary>
        private OfficeLength? GetParagraphTwips(string element, string attribute) {
            string? text = ParagraphPropertiesNode.Child(W, element).Attribute(W, attribute);
            return WordXml.ParseWholeTwips(text) is int twips ? OfficeLength.Points(twips / 20D) : null;
        }

        /// <summary>Sets or clears a twips attribute of a paragraph property element, adding the element when missing even to clear it.</summary>
        private void SetParagraphTwips(string element, string attribute, string? text) =>
            EditParagraphProperties().GetOrAddChild(W, element, WPPrView.Order).SetAttribute(W, attribute, text);

        /// <summary>
        /// Sets or clears one side of <c>w:ind</c> under its <c>w:left</c>/<c>w:right</c> name and drops the equivalent
        /// <c>w:start</c>/<c>w:end</c> spelling, so the two can't disagree.
        /// </summary>
        private void SetParagraphIndentation(string attribute, string alias, string? text) {
            OfficeXmlNode indentation = EditParagraphProperties().GetOrAddChild(W, "ind", WPPrView.Order);
            indentation.SetAttribute(W, attribute, text);
            indentation.RemoveAttribute(W, alias);
        }

        /// <summary>Turns a paragraph on/off property on by keeping its element without a value, or off by removing it.</summary>
        private void SetParagraphFlag(string name, bool value) {
            OfficeXmlNode properties = EditParagraphProperties();
            if (value) properties.GetOrAddChild(W, name, WPPrView.Order).RemoveAttribute(W, "val");
            else WordXmlEdits.RemoveChild(properties, name);
        }

        // Widow control is on unless it says otherwise; turning it off writes an explicit false.
        private void SetWidowControl(bool value) {
            if (value) SetParagraphFlag("widowControl", true);
            else WordXmlEdits.ReplaceChild(EditParagraphProperties(), "widowControl", WPPrView.Order, "false");
        }

        // Page break before is replaced by a bare element when set.
        private void SetPageBreakBefore(bool value) {
            OfficeXmlNode properties = EditParagraphProperties();
            if (value) WordXmlEdits.ReplaceChild(properties, "pageBreakBefore", WPPrView.Order);
            else WordXmlEdits.RemoveChild(properties, "pageBreakBefore");
        }

        // Turning right-to-left on keeps an existing element as it is.
        private void SetBiDi(bool value) {
            OfficeXmlNode properties = EditParagraphProperties();
            if (value) {
                properties.GetOrAddChild(W, "bidi", WPPrView.Order);
            } else {
                WordXmlEdits.RemoveChild(properties, "bidi");
            }
            // Runs in links, fields and content controls belong to the paragraph too; those in a text box have their own.
            foreach (OfficeXmlNode run in WordFieldInventory.EnumerateFieldContent(ParagraphNode)
                .Where(node => node.IsW("r") && node.AncestorOrSelf(W, "p") == ParagraphNode && node.AncestorOrSelf(W, "moveFrom").IsNone).ToList())
                MarkRightToLeftRun(run);
        }

        /// <summary>
        /// Marks a run with Arabic or Hebrew text in a right-to-left paragraph. Word needs the mark on the run as well;
        /// without it, a full stop or bracket ends up at the wrong end of the text. A mark set here goes when the text or
        /// paragraph no longer needs it; one from the file stays.
        /// </summary>
        internal static void MarkRightToLeftRun(OfficeXmlNode run) {
            if (run.Tree is not { } tree) return;
            OfficeXmlNode mark = run.WChild("rPr").WChild("rtl");
            if (run.AncestorOrSelf(W, "p").WChild("pPr").WChild("bidi").OnOff() == true &&
                run.Elements().Any(child => child.IsW("t") && OfficeTextElements.ContainsRightToLeft(child.InnerText))) {
                if (mark.IsNone) AddedRightToLeftMarks.GetOrCreateValue(tree).Add(run.GetOrPrependChild(W, "rPr").GetOrAddChild(W, "rtl", WRPrView.Order).Node);
            } else if (!mark.IsNone && AddedRightToLeftMarks.TryGetValue(tree, out HashSet<int>? added) && added.Remove(mark.Node)) {
                mark.Remove();
            }
        }

        private static readonly System.Runtime.CompilerServices.ConditionalWeakTable<OfficeXmlTree, HashSet<int>> AddedRightToLeftMarks = new();

        /// <summary>The <c>w:spacing</c> line attributes, as written.</summary>
        private void GetLineAttributes(out string? line, out string? rule) {
            OfficeXmlNode spacing = ParagraphPropertiesNode.Child(W, "spacing");
            line = spacing.Attribute(W, "line");
            rule = spacing.Attribute(W, "lineRule");
        }

        /// <summary>
        /// Sets or clears <c>w:spacing</c> line attributes. Clearing both leaves a paragraph without spacing as it is;
        /// anything else adds the paragraph properties and the spacing element when missing.
        /// </summary>
        private void SetLineAttributes(bool setLine, string? line, bool setRule, string? rule) {
            if (line == null && rule == null && (setLine || setRule)) {
                OfficeXmlNode existing = ParagraphPropertiesNode.Child(W, "spacing");
                if (!existing.IsNone) {
                    EditParagraphProperties();
                    // The attributes are cleared even when no value is written in their place.
                    if (setLine) existing.SetAttribute(W, "line", null);
                    if (setRule) existing.SetAttribute(W, "lineRule", null);
                    return;
                }
                if (setLine && setRule) return;
            }
            OfficeXmlNode spacing = EditParagraphProperties().GetOrAddChild(W, "spacing", WPPrView.Order);
            if (setLine) spacing.SetAttribute(W, "line", line);
            if (setRule) spacing.SetAttribute(W, "lineRule", rule);
        }

        // Indentation is written with the invariant culture, spacing with the current one, as 3.x wrote them.
        private static string? IndentationText(OfficeLength? value) =>
            checked((int?)value?.ToTwips())?.ToString(CultureInfo.InvariantCulture);

        // Clearing spacing writes an empty value rather than removing the attribute.
        private static string SpacingText(OfficeLength? value) => checked((int?)value?.ToTwips())?.ToString() ?? string.Empty;
    }

    /// <summary>The XML tokens of <see cref="WordUnderlineStyle"/>, in declaration order.</summary>
    internal static class WordParagraphAlignmentTokens {
        private static readonly string[] Tokens = {
            "left", "start", "center", "right", "end", "both", "mediumKashida", "distribute", "numTab", "highKashida",
            "lowKashida", "thaiDistribute"
        };

        internal static string ToToken(WordParagraphAlignment alignment) => Tokens[(int)alignment];

        internal static bool TryParse(string token, out WordParagraphAlignment alignment) {
            int index = Array.IndexOf(Tokens, token);
            alignment = index < 0 ? default : (WordParagraphAlignment)index;
            return index >= 0;
        }
    }

    /// <summary>The <c>ST_TextDirection</c> tokens for <see cref="WordTextDirection"/>, in enum order.</summary>
    internal static class WordTextDirectionTokens {
        private static readonly string[] Tokens = {
            "lrTb", "tb", "tbRl", "rl", "btLr", "lr", "lrTbV", "tbV", "tbRlV", "rlV", "tbLrV", "lrV"
        };

        internal static string ToToken(WordTextDirection direction) => Tokens[(int)direction];

        internal static bool TryParse(string token, out WordTextDirection direction) {
            int index = Array.IndexOf(Tokens, token);
            direction = (WordTextDirection)Math.Max(index, 0);
            return index >= 0;
        }
    }

    internal static class WordUnderlineStyleTokens {
        private static readonly string[] Tokens = {
            "single", "words", "double", "thick", "dotted", "dottedHeavy", "dash", "dashedHeavy", "dashLong", "dashLongHeavy",
            "dotDash", "dashDotHeavy", "dotDotDash", "dashDotDotHeavy", "wave", "wavyHeavy", "wavyDouble", "none"
        };

        internal static string ToToken(WordUnderlineStyle style) => Tokens[(int)style];

        internal static bool TryParse(string token, out WordUnderlineStyle style) {
            int index = Array.IndexOf(Tokens, token);
            style = index < 0 ? default : (WordUnderlineStyle)index;
            return index >= 0;
        }
    }
}
