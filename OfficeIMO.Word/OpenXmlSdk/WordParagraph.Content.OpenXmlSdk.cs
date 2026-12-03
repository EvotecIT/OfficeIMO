using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using MathParagraph = DocumentFormat.OpenXml.Math.Paragraph;
using OfficeMath = DocumentFormat.OpenXml.Math.OfficeMath;
using WordDrawing = DocumentFormat.OpenXml.Wordprocessing.Drawing;

namespace OfficeIMO.Word {
    // The SDK elements a paragraph wraps once the SDK holds its document, and the SDK-typed members other files still
    // call. The paragraph's own logic reads and edits these through OfficeXmlNode handles; elements pass as object.
    public partial class WordParagraph {
        private Paragraph? _paragraphValue;

        /// <summary>The paragraph element. A paragraph read without the SDK resolves it here, opening the SDK package.</summary>
        internal Paragraph _paragraph {
            get {
                if (_ownedTree != null) ResolveOwnedToSdk();
                return _paragraphValue!;
            }
            set => _paragraphValue = value;
        }

        private Run? _runValue;

        internal Run? _run {
            get {
                if (_ownedTree != null) ResolveOwnedToSdk();
                return _runValue;
            }
            set => _runValue = value;
        }

        // GetFirstChild instead of the typed getters, which allocate on every read.
        internal RunProperties? _runProperties {
            get => _run?.GetFirstChild<RunProperties>();
            set {
                if (_run != null) _run.RunProperties = value;
            }
        }

        internal Text? _text => _run?.GetFirstChild<Text>();

        internal ParagraphProperties? _paragraphProperties => _paragraph?.GetFirstChild<ParagraphProperties>();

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

        internal readonly OfficeMath? _officeMath;
        internal SdtRun? _stdRun => InlineControl.SdkElement as SdtRun;
        internal readonly MathParagraph? _mathParagraph;

        private SimpleField? _simpleFieldValue;

        // Internal SDK callers that format the result run can explicitly resolve the field.
        internal SimpleField? _simpleField {
            get {
                if (_ownedTree != null && _authoredField?.CurrentNodes().SimpleField.Exists == true) ResolveOwnedToSdk();
                return _simpleFieldValue;
            }
            set => _simpleFieldValue = value;
        }

        private object? SdkRunElement {
            get => _run;
            set => _run = (Run?)value;
        }

        private object? SdkHyperlinkElement {
            get => _hyperlink;
            set => _hyperlink = value as Hyperlink;
        }

        private object? SdkEquationElement => (OpenXmlElement?)_officeMath ?? _mathParagraph;

        private object? SdkMathParagraphElement => _mathParagraph;

        private object? SdkInlineRunControlElement => _stdRun;

        private object? SdkSimpleFieldElement => _simpleField;

        private IEnumerable<OfficeXmlNode>? SdkFieldRunNodes => _runs?.Select(OfficeXmlNode.FromSdk);

        private bool SdkBindElements(object? paragraph, object? run, object? bookmark, bool hadRun = false) {
            if (paragraph is not Paragraph typed) return false;
            _paragraphValue = typed;
            _runValue = run as Run ?? (hadRun ? new Run() : null);
            _bookmarkStartValue = bookmark as BookmarkStart;
            return true;
        }

        /// <summary>
        /// Binds a paragraph still detached in the owned tree to an SDK paragraph built from a copy of its elements, before
        /// the tree is released when the SDK takes over the document.
        /// </summary>
        internal void BindDetachedToSdk(OfficeXmlTree tree) {
            if (!ReferenceEquals(_ownedTree, tree) || !IsDetachedIn(tree)) return;
            int paragraphNode = _ownedParagraphNode, runNode = _ownedRunNode, bookmarkNode = _ownedBookmarkNode;
            _ownedTree = null;
            SdkBindDetached(tree, paragraphNode, runNode, bookmarkNode);
        }

        private bool SdkBindDetached(OfficeXmlTree tree, int paragraphNode, int runNode, int bookmarkNode) {
            Paragraph paragraph = OfficeSdkXml.CreateFromTree(new Body(), tree, paragraphNode) as Paragraph
                ?? new Paragraph(System.Text.Encoding.UTF8.GetString(tree.WriteElement(paragraphNode)));
            return SdkBindElements(paragraph, Child(runNode), Child(bookmarkNode), runNode != NoNode);

            OpenXmlElement? Child(int node) {
                if (node == NoNode || tree.ParentOf(node) != paragraphNode) return null;
                int index = 0;
                for (int child = tree.FirstChildOf(paragraphNode); child != node; child = tree.NextSiblingOf(child)) index++;
                return paragraph.ChildElements.ElementAtOrDefault(index);
            }
        }

        private void SdkBindField(object? simple, List<OfficeXmlNode> runs) {
            _simpleField = (SimpleField?)simple;
            _runs = _simpleField == null ? runs.Select(run => (Run)run.SdkElement!).ToList() : null;
        }

        private static bool IsSdkParagraph(object? element) => element is Paragraph;

        private static OfficeXmlNode SdkSectionNode(WordSection section) => OfficeXmlNode.FromSdk(section._sectionProperties);

        private void SdkInsertAfterSelf(WordParagraph paragraph) => _paragraph.InsertAfterSelf(paragraph._paragraph);

        private static WordParagraph SdkWrap(WordDocument document, object paragraph, object? run) => run == null
            ? new WordParagraph(document, (Paragraph)paragraph)
            : new WordParagraph(document, (Paragraph)paragraph, (Run)run);

        private static WordParagraph SdkWrap(WordDocument document, object paragraph, object run, object? parent) =>
            new WordParagraph(document, (Paragraph)paragraph, (Run)run, parent);

        private static WordParagraph SdkWrapHyperlink(WordDocument document, object paragraph, object hyperlink) =>
            new WordParagraph(document, (Paragraph)paragraph, (Hyperlink)hyperlink);

        private static WordParagraph SdkWrapEquation(WordDocument document, object paragraph, object equation) =>
            equation is OfficeMath math
                ? new WordParagraph(document, (Paragraph)paragraph, math)
                : new WordParagraph(document, (Paragraph)paragraph, (MathParagraph)equation);

        private static WordParagraph SdkWrapField(WordDocument document, object paragraph, object? simple, List<OfficeXmlNode> runs) =>
            simple is SimpleField field
                ? new WordParagraph(document, (Paragraph)paragraph, field)
                : new WordParagraph(document, (Paragraph)paragraph, runs.Select(run => (Run)run.SdkElement!).ToList());

        private WordField? SdkField => _simpleField is not null || _runs is not null
            ? WrapSdkField(_document, _paragraph, _simpleField, _runs) : null;

        internal static WordField WrapSdkField(WordDocument document, Paragraph paragraph, SimpleField? simple, List<Run>? runs) =>
            new WordField(document, OfficeXmlNode.FromSdk(paragraph), OfficeXmlNode.FromSdk(simple),
                runs?.Select(OfficeXmlNode.FromSdk).ToList(),
                runs == null ? null : replacement => {
                    runs.Clear();
                    runs.Add((Run)replacement.SdkElement!);
                });

        private WordBookmark? SdkBookmark => _bookmarkStart is not null ? new WordBookmark(_document, SdkParagraphNode, OfficeXmlNode.FromSdk(_bookmarkStart)) : null;

        private void SdkRememberBookmark(OfficeXmlNode start) => _bookmarkStart = (BookmarkStart?)start.SdkElement;

        internal OpenXmlElement Location() {
            _ = _paragraph;
            return (OpenXmlElement)StoryLocationNode().SdkElement!;
        }

        internal Run VerifyRun() => (Run)SdkVerifyRunNode().SdkElement!;

        internal RunProperties VerifyRunProperties() => (RunProperties)VerifyRunPropertiesNode().SdkElement!;

        private RunProperties VerifyRunProperties(Hyperlink hyperlink, Run? run, RunProperties? runProperties) =>
            (RunProperties)VerifyHyperlinkRunPropertiesNode(OfficeXmlNode.FromSdk(hyperlink), OfficeXmlNode.FromSdk(run)).SdkElement!;

        /// <summary>Enumerates direct run content while selecting the active markup-compatibility branch.</summary>
        internal IEnumerable<OpenXmlElement> EnumerateEffectiveRunContent() =>
            EffectiveRunContentNodes().Select(node => (OpenXmlElement)node.SdkElement!);

        internal static bool DrawingOwnsChart(WordDrawing drawing) => DrawingNodeOwnsChart(OfficeXmlNode.FromSdk(drawing));

        internal static void EnsureParagraphCanBeInserted(WordDocument document, OpenXmlElement anchorElement, WordParagraph candidate,
            string operationDescription, WordParagraph? anchorParagraph = null) =>
            EnsureParagraphCanBeInserted(document, OfficeXmlNode.FromSdk(anchorElement), candidate, operationDescription, anchorParagraph);

        /// <summary>
        /// Initializes a new paragraph.
        /// </summary>
        /// <param name="document">Parent document.</param>
        /// <param name="newParagraph">Create a new paragraph element.</param>
        /// <param name="newRun">Create a new run inside the paragraph.</param>
        public WordParagraph(WordDocument? document = null, bool newParagraph = true, bool newRun = true) {
            // A paragraph created without a document is held by a document of its own until it is added to one.
            if (newParagraph && document == null) document = WordDocument.CreateDetachedParagraphHost();
            this._document = document!;

            if (newParagraph && document?._ownedModel is { } model) {
                // A paragraph for a document on OfficeIMO's own package starts as a detached element of its tree.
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
                document.TrackDetachedParagraph(this);
                InvalidateParent();
                return;
            }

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

        internal WordParagraph(WordDocument document, Paragraph paragraph) {
            this._document = document;
            this._paragraph = paragraph;
            InvalidateParent();
        }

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
            InvalidateParent();
        }

        internal WordParagraph(WordDocument document, Paragraph paragraph, List<Run> runs) {
            _document = document;
            _paragraph = paragraph;
            _runs = runs;
            InvalidateParent();
        }

        internal WordParagraph(WordDocument document, Paragraph paragraph, SimpleField simpleField) {
            _document = document;
            _paragraph = paragraph;
            _simpleField = simpleField;
            InvalidateParent();
        }

        internal WordParagraph(WordDocument document, Paragraph paragraph, BookmarkStart bookmarkStart) {
            _document = document;
            _paragraph = paragraph;
            _bookmarkStart = bookmarkStart;
            InvalidateParent();
        }

        internal WordParagraph(WordDocument document, Paragraph paragraph, OfficeMath officeMath) {
            _document = document;
            _paragraph = paragraph;
            _officeMath = officeMath;
            InvalidateParent();
        }

        internal WordParagraph(WordDocument document, Paragraph paragraph, SdtRun stdRun) {
            _document = document;
            _paragraph = paragraph;
            InlineControl = OfficeXmlNode.FromSdk(stdRun);
            InvalidateParent();
        }

        internal WordParagraph(WordDocument document, Paragraph paragraph, MathParagraph mathParagraph) {
            _document = document;
            _paragraph = paragraph;
            _mathParagraph = mathParagraph;
            InvalidateParent();
        }
    }

    public partial class WordDocument {
        /// <summary>The theme's color scheme <see cref="ReadColorScheme"/> reads, as an element handle.</summary>
        internal OfficeXmlNode ReadColorSchemeNode => OfficeXmlNode.FromSdk(ReadColorScheme);
    }
}
