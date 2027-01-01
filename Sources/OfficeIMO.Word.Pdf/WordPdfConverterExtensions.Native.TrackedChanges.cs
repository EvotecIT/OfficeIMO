using System.Globalization;

namespace OfficeIMO.Word.Pdf {

    public static partial class WordPdfConverterExtensions {
        private static readonly AsyncLocal<WordPdfMarkupView?> NativeTrackedChangeViewScope = new();

        private static WordPdfMarkupView CurrentNativeTrackedChangeView =>
            NativeTrackedChangeViewScope.Value ?? WordPdfMarkupView.AllMarkup;

        /// <summary>True when tracked insertions and deletions are drawn as markup rather than accepted.</summary>
        private static bool ShowsNativeRevisionMarkup => CurrentNativeTrackedChangeView != WordPdfMarkupView.Final;

        private static IDisposable UseNativeTrackedChangeView(WordPdfMarkupView view) {
            WordPdfMarkupView? previous = NativeTrackedChangeViewScope.Value;
            NativeTrackedChangeViewScope.Value = view;
            // Paragraphs deleted as a whole exist only in the markup view, where they are struck through.
            IDisposable? deletedParagraphs = view != WordPdfMarkupView.Final
                ? global::OfficeIMO.Word.OpenXml.WordOwnedParagraphs.IncludeDeletedRevisionParagraphs() : null;
            return new NativeTrackedChangeViewRestore(previous, deletedParagraphs);
        }

        private sealed class NativeTrackedChangeViewRestore : IDisposable {
            private readonly WordPdfMarkupView? _previous;
            private readonly IDisposable? _deletedParagraphs;
            private bool _disposed;

            internal NativeTrackedChangeViewRestore(WordPdfMarkupView? previous, IDisposable? deletedParagraphs) {
                _previous = previous;
                _deletedParagraphs = deletedParagraphs;
            }

            public void Dispose() {
                if (_disposed) return;
                _disposed = true;
                _deletedParagraphs?.Dispose();
                NativeTrackedChangeViewScope.Value = _previous;
            }
        }

        /// <summary>
        /// Returns the revision container a visible-run traversal should enter,
        /// or <see cref="OfficeXmlNode.None"/> when the current view omits it.
        /// </summary>
        private static OfficeXmlNode GetNativeVisibleRevisionContainer(OfficeXmlNode element) {
            if (element.IsTrackedChangeContainer() && element.LocalName is "ins" or "moveTo") return element;
            if (element.IsTrackedChangeContainer() && element.LocalName is "del" or "moveFrom" &&
                ShowsNativeRevisionMarkup) return element;
            return default;
        }

        /// <summary>
        /// Applies the markup view's revision formatting to a run inside a tracked change.
        /// Returns the source run unchanged in the final view or outside revisions.
        /// </summary>
        private static OfficeXmlNode ApplyNativeTrackedChangeMarkup(OfficeXmlNode sourceRun) =>
            ApplyNativeTrackedChangeMarkup(sourceRun, sourceRun);

        /// <summary>
        /// Applies the markup view's revision formatting to <paramref name="sourceRun"/> when <paramref name="content"/>
        /// sits inside a tracked change, such as an equation inside <c>w:del</c> drawn with its run's formatting.
        /// </summary>
        private static OfficeXmlNode ApplyNativeTrackedChangeMarkup(OfficeXmlNode sourceRun, OfficeXmlNode content, bool pageNumber = false) {
            if (!ShowsNativeRevisionMarkup) return sourceRun;
            bool deleted = false;
            bool inserted = false;
            OfficeXmlNode revision = default;
            for (OfficeXmlNode ancestor = content.Parent; !ancestor.IsNone && !ancestor.IsW("p"); ancestor = ancestor.Parent) {
                if (ancestor.IsW("del") || ancestor.IsW("moveFrom")) deleted = true;
                else if (ancestor.IsW("ins") || ancestor.IsW("moveTo")) inserted = true;
                else continue;
                if (revision.IsNone) revision = ancestor;
            }
            if (!deleted && !inserted) return sourceRun;
            // The paragraphs of a text box carry their own revisions, and its frame, list labels and theme colours need its place in the document.
            if (sourceRun == content && HoldsOnlyNativeTextBoxes(sourceRun)) return sourceRun;
            // Every reading of a run gets the same markup, so what one finds in it, such as a picture, another recognizes.
            if (sourceRun == content && !pageNumber && CurrentNativeReviewMarkup?.GetMarkupRun(sourceRun) is { Exists: true } known) return known;

            OfficeXmlNode markupRun = sourceRun.Clone();
            if (deleted) {
                foreach (OfficeXmlNode deletedText in markupRun.WElements("delText").ToList()) {
                    OfficeXmlNode text = markupRun.CreateElement(WordXml.W, "t");
                    text.SetInnerText(deletedText.InnerText);
                    text.SetAttribute(WordXml.Xml, "space", "preserve");
                    deletedText.InsertAfterSelf(text);
                    deletedText.Remove();
                }
            }
            OfficeXmlNode properties = markupRun.GetOrPrependChild(WordXml.W, "rPr");
            // Word fills in a page number again on every page: the new text is struck through where it was deleted, but
            // takes neither the reviewer's colour nor the underline of an insertion.
            if (!pageNumber) {
                properties.RemoveChildren(WordXml.W, "color");
                AppendNativeMarkupProperty(properties, "color", GetNativeRevisionColor(revision));
            }
            if (deleted) {
                properties.RemoveChildren(WordXml.W, "strike");
                properties.RemoveChildren(WordXml.W, "dstrike");
                AppendNativeMarkupProperty(properties, IsNativeMove(revision) ? "dstrike" : "strike", null);
            } else if (!pageNumber) {
                properties.RemoveChildren(WordXml.W, "u");
                AppendNativeMarkupProperty(properties, "u", IsNativeMove(revision) ? "double" : "single");
            }
            MapNativeRevisionMarkupRun(sourceRun, markupRun, reuse: sourceRun == content && !pageNumber);
            return markupRun;
        }

        private static bool HoldsOnlyNativeTextBoxes(OfficeXmlNode run) => run.HasDescendant(WordXml.W, "txbxContent") &&
            run.Elements().All(child => child.IsW("rPr") || child.IsW("lastRenderedPageBreak") || child.HasDescendant(WordXml.W, "txbxContent"));

        private static bool IsNativeContentRevision(OfficeXmlNode node) =>
            node.IsW("ins") || node.IsW("del") || node.IsW("moveFrom") || node.IsW("moveTo");

        /// <summary>How the markup view marks a list label: struck when removed, otherwise underlined.</summary>
        private readonly struct NativeListMarkerRevision {
            internal NativeListMarkerRevision(bool deleted, OfficeXmlNode revision, bool coversSuffix) {
                Deleted = deleted;
                // A number that changed with those before it has no revision of its own.
                Color = global::OfficeIMO.OfficeColor.Parse(revision.Exists ? GetNativeRevisionColor(revision) : GetNativeRenumberingColor());
                Style = IsNativeMove(revision) ? global::OfficeIMO.OfficeTextDecorationStyle.Double : global::OfficeIMO.OfficeTextDecorationStyle.Single;
                CoversSuffix = coversSuffix;
            }

            internal bool Deleted { get; }
            internal global::OfficeIMO.OfficeColor Color { get; }
            internal global::OfficeIMO.OfficeTextDecorationStyle Style { get; }
            /// <summary>Whether the rule runs on through the tab or space after the label.</summary>
            internal bool CoversSuffix { get; }
        }

        /// <summary>
        /// The tracked change a list label shows: its paragraph mark's, or one that put the paragraph into the list or took
        /// it out. A label belongs to its paragraph mark, so changes to the text beside it leave it alone. A label that differs
        /// from the one before the changes is a new one, whatever changed it.
        /// </summary>
        private static NativeListMarkerRevision? GetNativeListMarkerRevision(WordParagraph paragraph) {
            if (!ShowsNativeRevisionMarkup) return null;
            OfficeXmlNode properties = paragraph.Node().WChild("pPr");
            OfficeXmlNode mark = properties.WChild("rPr");
            if (FirstExisting(mark.WChild("del"), mark.WChild("moveFrom")) is { Exists: true } deletion)
                return new NativeListMarkerRevision(deleted: true, deletion, coversSuffix: true);
            WordDocumentTraversal.ListInfo? info = WordDocumentTraversal.GetListInfo(paragraph);
            WordDocumentTraversal.ListRevision numbering = info?.Revision ?? default;
            if (numbering == WordDocumentTraversal.ListRevision.Removed)
                return new NativeListMarkerRevision(deleted: true, properties.WChild("pPrChange"), coversSuffix: false);
            if (FirstExisting(mark.WChild("ins"), mark.WChild("moveTo")) is { Exists: true } insertion)
                return new NativeListMarkerRevision(deleted: false, insertion, coversSuffix: true);
            return numbering == WordDocumentTraversal.ListRevision.Added || info?.Former != null
                ? new NativeListMarkerRevision(deleted: false, properties.WChild("pPrChange"), coversSuffix: true) : null;

            static OfficeXmlNode FirstExisting(OfficeXmlNode first, OfficeXmlNode second) => first.Exists ? first : second;
        }

        private static void AppendNativeMarkupProperty(OfficeXmlNode properties, string localName, string? value) {
            OfficeXmlNode property = properties.CreateElement(WordXml.W, localName);
            if (value != null) property.SetAttribute(WordXml.W, "val", value);
            properties.Append(property);
        }

        private static void ReportNativeTrackedChanges(WordDocument document, WordPdfExportOptions options) {
            if (document.DocumentNode().IsNone) return;
            int insertions = 0;
            int deletions = 0;
            int formatting = 0;
            foreach (OfficeXmlNode root in EnumerateNativeRevisionRoots(document)) {
                foreach (OfficeXmlNode element in root.DescendantElements()) {
                    switch (ClassifyNativeRevision(element)) {
                        case NativeRevisionKind.Insertion: insertions++; break;
                        case NativeRevisionKind.Deletion: deletions++; break;
                        case NativeRevisionKind.Formatting: formatting++; break;
                    }
                }
            }

            if (options.Markup == WordPdfMarkupView.Final) {
                if (insertions == 0 && deletions == 0 && formatting == 0) return;
                string counts = insertions.ToString(CultureInfo.InvariantCulture) + " insertion(s), " +
                    deletions.ToString(CultureInfo.InvariantCulture) + " deletion(s) and " +
                    formatting.ToString(CultureInfo.InvariantCulture) + " formatting change(s)";
                string message = "Tracked changes (" + counts + ") are shown as the final document: insertions are current text, deleted text is omitted and formatting changes are applied. Set Markup to AllMarkup or Inline to show the revisions.";
                AddNativeExportWarning(options, "tracked-revisions-projected", "tracked changes", message);
            } else if (formatting > 0) {
                // Word lists formatting changes in balloons; the markup view draws the new formatting without them.
                AddNativeExportWarning(options, "tracked-formatting-changes-not-shown", "tracked changes",
                    formatting.ToString(CultureInfo.InvariantCulture) + " tracked formatting change(s) are drawn with the new formatting; the previous formatting is not shown.");
            }
        }

        private enum NativeRevisionKind { None, Insertion, Deletion, Formatting }

        /// <summary>
        /// Classifies a WordprocessingML revision element: inserted or deleted content, paragraph marks, table rows
        /// and cells, and property changes.
        /// </summary>
        private static NativeRevisionKind ClassifyNativeRevision(OfficeXmlNode element) {
            if (element.NamespaceId != WordXml.W) return NativeRevisionKind.None;
            if (element.IsTrackedChangeContainer())
                return element.LocalName is "ins" or "moveTo" ? NativeRevisionKind.Insertion : NativeRevisionKind.Deletion;
            OfficeXmlNode parent = element.Parent;
            switch (element.LocalName) {
                case "ins" or "del" when parent.IsW("trPr") || parent.IsW("rPr") && parent.Parent.IsW("pPr"):
                    // A row, or a paragraph mark.
                    return element.LocalName == "ins" ? NativeRevisionKind.Insertion : NativeRevisionKind.Deletion;
                case "cellIns":
                    return NativeRevisionKind.Insertion;
                case "cellDel":
                    return NativeRevisionKind.Deletion;
                case "cellMerge" or "rPrChange" or "pPrChange" or "tblPrChange" or "tblPrExChange" or "trPrChange" or
                    "tcPrChange" or "sectPrChange" or "tblGridChange" or "numberingChange":
                    return NativeRevisionKind.Formatting;
                default:
                    return NativeRevisionKind.None;
            }
        }

        private static IEnumerable<OfficeXmlNode> EnumerateNativeRevisionRoots(WordDocument document) {
            var roots = new List<OfficeXmlNode>();
            if (document.BodyNode() is { Exists: true } body) roots.Add(body);
            // Only the headers and footers a section shows; a retained first-page or even-page
            // story is not rendered unless its section setting turns it on.
            var stories = new HashSet<OfficeXmlNode>();
            foreach (WordSection section in document.Sections) {
                foreach (WordHeaderFooter story in EnumerateNativeActiveRunningStories(section)) {
                    OfficeXmlNode root = story.Node();
                    if (root.Exists && stories.Add(root)) roots.Add(root);
                }
            }
            // Only notes a visible reference in a rendered story points to are drawn; separators,
            // unreferenced notes and notes referenced only from hidden text are not.
            HashSet<NativeNoteKey> notes = CollectNativeRenderedNoteKeys(document);
            foreach (OfficeXmlNode root in roots) yield return root;
            foreach (OfficeXmlNode note in document.FootnotesNode().WElements("footnote"))
                if (WordXml.ParseInt64(note.WAttr("id")) is long id && notes.Contains(GetNativeFootnoteKey(id))) yield return note;
            foreach (OfficeXmlNode note in document.EndnotesNode().WElements("endnote"))
                if (WordXml.ParseInt64(note.WAttr("id")) is long id && notes.Contains(GetNativeEndnoteKey(id))) yield return note;
        }
    }
}
