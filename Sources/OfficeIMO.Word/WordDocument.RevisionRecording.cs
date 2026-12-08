using System.Globalization;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    public partial class WordDocument {
        private string? _revisionAuthor;
        // Whether edits are recorded as revisions, and whether formatting edits are, read from the settings on first use.
        private bool? _recordsRevisions;
        private bool? _recordsFormattingRevisions;

        /// <summary>
        /// Gets or sets the author written on revisions recorded while <see cref="TrackChanges"/> is on. When it isn't
        /// set, the document's last-modified-by name is used, then its creator, then the current user name. Setting an
        /// empty value goes back to that default.
        /// </summary>
        public string RevisionAuthor {
            get {
                if (!string.IsNullOrEmpty(_revisionAuthor)) return _revisionAuthor!;
                string? author = _ownedModel != null ? Properties.LastModifiedBy : null;
                if (string.IsNullOrEmpty(author) && _ownedModel != null) author = Properties.Creator;
                return string.IsNullOrEmpty(author) ? Environment.UserName : author!;
            }
            set => _revisionAuthor = value;
        }

        /// <summary>Whether edits made through the API are recorded as tracked revisions.</summary>
        internal bool RecordsRevisions =>
            _recordsRevisions ??= _ownedModel != null && !IsDetachedParagraphHost && Settings.TrackRevisions;

        /// <summary>Whether run and paragraph formatting edits are recorded as tracked formatting changes.</summary>
        internal bool RecordsFormattingRevisions =>
            RecordsRevisions && (_recordsFormattingRevisions ??= Settings.TrackFormatting);

        // Formatting changes recorded before the setter that asked for them ran. A setter that leaves the properties as
        // they were has nothing to record, so these are checked once it has run.
        private List<OfficeXmlNode>? _pendingFormattingChanges;
        // Every formatting change recorded in this session; a later setter on the same properties checks it again.
        private HashSet<OfficeXmlNode>? _recordedFormattingChanges;

        internal void AddPendingFormattingChange(OfficeXmlNode change) {
            (_pendingFormattingChanges ??= new()).Add(change);
            (_recordedFormattingChanges ??= new()).Add(change);
        }

        /// <summary>Checks a change recorded in this session again after the next setter on its properties.</summary>
        internal void RecheckFormattingChange(OfficeXmlNode change) {
            if (_recordedFormattingChanges?.Contains(change) == true) (_pendingFormattingChanges ??= new()).Add(change);
        }

        /// <summary>Drops recorded formatting changes whose properties ended up the same as the ones they stored.</summary>
        internal void SettleFormattingRevisions() {
            if (_pendingFormattingChanges is not { Count: > 0 } pending) return;
            _pendingFormattingChanges = null;
            foreach (OfficeXmlNode change in pending) WordRevisionRecorder.RemoveIfUnchanged(change);
        }

        /// <summary>Reads the tracking settings again on next use.</summary>
        internal void ResetRevisionRecording() {
            _recordsRevisions = null;
            _recordsFormattingRevisions = null;
        }
    }

    /// <summary>
    /// Records edits as tracked changes (ECMA-376 Part 1, 17.13.5): inserted content in <c>w:ins</c>, removed content in
    /// <c>w:del</c> with its text as <c>w:delText</c>, added and removed paragraph marks in the mark's run properties, and
    /// formatting changes as <c>w:rPrChange</c> and <c>w:pPrChange</c> holding the properties before the first change.
    /// Content the same author inserted is edited in place, as Word does.
    /// </summary>
    internal static class WordRevisionRecorder {
        private const int W = OfficeXmlNamespaces.WordprocessingML;

        private static OfficeXmlNode CreateRevision(WordDocument document, OfficeXmlNode context, string kind) {
            OfficeXmlNode revision = context.CreateElement(W, kind);
            revision.SetAttribute(W, "id", WordHeadersAndFooters.GenerateRevisionId());
            revision.SetAttribute(W, "author", document.RevisionAuthor);
            revision.SetAttribute(W, "date", DateTime.UtcNow.ToString("yyyy-MM-dd'T'HH:mm:ss'Z'", CultureInfo.InvariantCulture));
            return revision;
        }

        private static bool IsByAuthor(WordDocument document, OfficeXmlNode revision) =>
            string.Equals(revision.Attribute(W, "author"), document.RevisionAuthor, StringComparison.Ordinal);

        /// <summary>Whether <paramref name="node"/> sits in an insertion by the current author within its paragraph.</summary>
        internal static bool IsOwnInsertion(WordDocument document, OfficeXmlNode node) {
            for (OfficeXmlNode ancestor = node.Parent; ancestor.Exists && !ancestor.Is(W, "p"); ancestor = ancestor.Parent) {
                if (ancestor.Is(W, "ins")) return IsByAuthor(document, ancestor);
            }
            return false;
        }

        private static bool IsDeleted(OfficeXmlNode node) {
            for (OfficeXmlNode ancestor = node.Parent; ancestor.Exists && !ancestor.Is(W, "p"); ancestor = ancestor.Parent) {
                if (ancestor.NamespaceId == W && ancestor.LocalName is "del" or "moveFrom") return true;
            }
            return false;
        }

        /// <summary>The runs of the paragraph that are not already deleted, in document order.</summary>
        internal static List<OfficeXmlNode> LiveRuns(OfficeXmlNode paragraph) {
            var runs = new List<OfficeXmlNode>();
            Collect(paragraph);
            return runs;

            void Collect(OfficeXmlNode container) {
                foreach (OfficeXmlNode child in container.Elements()) {
                    if (child.NamespaceId != W) continue;
                    switch (child.LocalName) {
                        case "r":
                            runs.Add(child);
                            break;
                        case "ins":
                        case "moveTo":
                        case "hyperlink":
                        case "fldSimple":
                        case "smartTag":
                        case "customXml":
                        case "dir":
                        case "bdo":
                            Collect(child);
                            break;
                        case "sdt":
                            Collect(child.Child(W, "sdtContent"));
                            break;
                    }
                }
            }
        }

        /// <summary>
        /// Whether the paragraph was inserted by the current author: its mark is marked inserted and all of its content is
        /// the author's insertion.
        /// </summary>
        internal static bool IsOwnInsertedParagraph(WordDocument document, OfficeXmlNode paragraph) {
            OfficeXmlNode mark = paragraph.Child(W, "pPr").Child(W, "rPr").Child(W, "ins");
            if (mark.IsNone || !IsByAuthor(document, mark)) return false;
            foreach (OfficeXmlNode run in LiveRuns(paragraph)) {
                if (!IsOwnInsertion(document, run)) return false;
            }
            return true;
        }

        /// <summary>Wraps inline content in an insertion, joining the author's insertion right before it.</summary>
        internal static void MarkInserted(WordDocument document, OfficeXmlNode content) {
            if (content.IsNone || content.Parent.IsNone || IsOwnInsertion(document, content) || IsDeleted(content)) return;
            Wrap(document, content, "ins");
        }

        private static void Wrap(WordDocument document, OfficeXmlNode content, string kind) {
            OfficeXmlNode previous = content.PreviousSibling;
            while (previous.Exists && !previous.IsModelElement()) previous = previous.PreviousSibling;
            OfficeXmlNode revision = previous.Is(W, kind) && IsByAuthor(document, previous)
                ? previous
                : content.Parent.InsertBefore(CreateRevision(document, content, kind), content);
            content.Remove();
            revision.Append(content);
        }

        /// <summary>
        /// Marks a run deleted: its text becomes deleted text inside a <c>w:del</c>. A run the current author inserted is
        /// removed instead, along with an insertion it leaves empty.
        /// </summary>
        internal static void MarkDeleted(WordDocument document, OfficeXmlNode run) {
            if (run.IsNone || run.Parent.IsNone || IsDeleted(run)) return;
            if (IsOwnInsertion(document, run)) {
                OfficeXmlNode parent = run.Parent;
                run.Remove();
                if (parent.Is(W, "ins") && !parent.Elements().Any()) parent.Remove();
                return;
            }
            ConvertToDeletedText(run);
            Wrap(document, run, "del");
        }

        private static void ConvertToDeletedText(OfficeXmlNode run) {
            foreach (OfficeXmlNode text in run.Elements().ToArray()) {
                string? name = text.Is(W, "t") ? "delText" : text.Is(W, "instrText") ? "delInstrText" : null;
                if (name == null) continue;
                OfficeXmlNode deleted = text.CreateElement(W, name);
                deleted.SetInnerText(text.InnerText);
                deleted.SetAttribute(OfficeXmlNamespaces.Xml, "space", "preserve");
                text.Parent.InsertBefore(deleted, text);
                text.Remove();
            }
        }

        /// <summary>
        /// Builds a detached <c>w:del</c> holding copies of the text of <paramref name="runs"/>, for text about to be
        /// replaced. Runs the current author inserted are left out; none when there is no such text.
        /// </summary>
        internal static OfficeXmlNode CaptureReplacedText(WordDocument document, IReadOnlyList<OfficeXmlNode> runs) {
            OfficeXmlNode deletion = default;
            foreach (OfficeXmlNode run in runs) {
                if (IsOwnInsertion(document, run) || IsDeleted(run)) continue;
                OfficeXmlNode copy = run.Clone();
                bool hasContent = false;
                foreach (OfficeXmlNode child in copy.Elements().ToArray()) {
                    if (child.Is(W, "rPr")) continue;
                    if (child.NamespaceId == W && child.LocalName is "t" or "tab" or "ptab" or "br" or "cr" or "noBreakHyphen" or "softHyphen") {
                        hasContent |= !child.Is(W, "t") || child.InnerText.Length > 0;
                        continue;
                    }
                    child.Remove();
                }
                if (!hasContent) continue;
                ConvertToDeletedText(copy);
                if (deletion.IsNone) deletion = CreateRevision(document, run, "del");
                deletion.Append(copy);
            }
            return deletion;
        }

        /// <summary>Whether the runs hold field characters or instructions, whose replacement isn't recorded.</summary>
        internal static bool HasFieldMarkup(IReadOnlyList<OfficeXmlNode> runs) =>
            runs.Any(run => run.Elements().Any(child => child.Is(W, "fldChar") || child.Is(W, "instrText")));

        /// <summary>
        /// Marks a paragraph inserted: its content goes in insertions and its mark is marked inserted. A paragraph added
        /// last in its container also marks the mark of the paragraph before it, so rejecting the change joins the two
        /// back into the original paragraph.
        /// </summary>
        internal static void RecordInsertedParagraph(WordDocument document, OfficeXmlNode paragraph) {
            if (!document.RecordsRevisions || paragraph.IsNone) return;
            foreach (OfficeXmlNode run in LiveRuns(paragraph)) MarkInserted(document, run);
            MarkParagraph(document, paragraph, "ins");
            if (paragraph.Parent.IsNone) return;
            OfficeXmlNode next = paragraph.NextSibling;
            while (next.Exists && !(next.NamespaceId == W && next.LocalName is "p" or "tbl" or "sdt" or "sectPr")) next = next.NextSibling;
            if (next.Exists && !next.Is(W, "sectPr")) return;
            OfficeXmlNode previous = paragraph.PreviousSibling;
            while (previous.Exists && !(previous.NamespaceId == W && previous.LocalName is "p" or "tbl" or "sdt")) previous = previous.PreviousSibling;
            if (previous.Is(W, "p") && previous.Child(W, "pPr").Child(W, "sectPr").IsNone) MarkParagraph(document, previous, "ins");
        }

        /// <summary>
        /// Marks a paragraph removed: its content is marked deleted and its mark is marked deleted. Returns false when the
        /// current author inserted the whole paragraph, which is then removed outright.
        /// </summary>
        internal static bool RecordRemovedParagraph(WordDocument document, OfficeXmlNode paragraph) {
            if (IsOwnInsertedParagraph(document, paragraph)) return false;
            foreach (OfficeXmlNode run in LiveRuns(paragraph)) MarkDeleted(document, run);
            MarkParagraph(document, paragraph, "del");
            return true;
        }

        private static void MarkParagraph(WordDocument document, OfficeXmlNode paragraph, string kind) {
            OfficeXmlNode properties = paragraph.Child(W, "pPr");
            if (properties.IsNone) properties = paragraph.InsertBefore(paragraph.CreateElement(W, "pPr"), paragraph.FirstChild);
            OfficeXmlNode mark = properties.GetOrAddChild(W, "rPr", WPPrView.Order);
            OfficeXmlNode existing = mark.Child(W, kind);
            if (existing.Exists) return;
            // A mark's insertion comes before its deletion, and both before the mark's formatting.
            OfficeXmlNode reference = mark.FirstChild;
            if (kind == "del") {
                OfficeXmlNode inserted = mark.Child(W, "ins");
                if (inserted.Exists) reference = inserted.NextSibling;
            }
            mark.InsertBefore(CreateRevision(document, mark, kind), reference);
        }

        /// <summary>
        /// Keeps the run properties as they are before their first tracked change in a <c>w:rPrChange</c>. Runs the
        /// current author inserted, and runs already holding a change, are left as they are.
        /// </summary>
        internal static void RecordRunFormatting(WordDocument document, OfficeXmlNode properties) {
            if (!document.RecordsFormattingRevisions || properties.IsNone) return;
            document.SettleFormattingRevisions();
            OfficeXmlNode existing = properties.Child(W, "rPrChange");
            if (existing.Exists) {
                document.RecheckFormattingChange(existing);
                return;
            }
            OfficeXmlNode run = properties.Parent;
            if (IsOwnInsertion(document, run) || IsDeleted(run)) return;
            OfficeXmlNode change = CreateRevision(document, properties, "rPrChange");
            OfficeXmlNode previous = change.Append(change.CreateElement(W, "rPr"));
            foreach (OfficeXmlNode child in properties.Elements()) previous.Append(child.Clone());
            document.AddPendingFormattingChange(properties.Append(change));
        }

        /// <summary>
        /// Keeps the paragraph properties as they are before their first tracked change in a <c>w:pPrChange</c>, without
        /// the paragraph mark's run properties and section properties, which the change doesn't cover. Paragraphs the
        /// current author inserted, and paragraphs already holding a change, are left as they are.
        /// </summary>
        internal static void RecordParagraphFormatting(WordDocument document, OfficeXmlNode properties) {
            if (!document.RecordsFormattingRevisions || properties.IsNone) return;
            document.SettleFormattingRevisions();
            OfficeXmlNode existing = properties.Child(W, "pPrChange");
            if (existing.Exists) {
                document.RecheckFormattingChange(existing);
                return;
            }
            OfficeXmlNode paragraph = properties.Parent;
            if (!paragraph.Is(W, "p") || IsOwnInsertedParagraph(document, paragraph)) return;
            OfficeXmlNode change = CreateRevision(document, properties, "pPrChange");
            OfficeXmlNode previous = change.Append(change.CreateElement(W, "pPr"));
            foreach (OfficeXmlNode child in properties.Elements()) {
                if (child.NamespaceId == W && child.LocalName is "rPr" or "sectPr" or "pPrChange") continue;
                previous.Append(child.Clone());
            }
            document.AddPendingFormattingChange(properties.Append(change));
        }

        /// <summary>
        /// Removes a formatting change when the properties beside it, apart from what the change doesn't cover, are the
        /// same as the ones it stored.
        /// </summary>
        internal static void RemoveIfUnchanged(OfficeXmlNode change) {
            OfficeXmlNode properties = change.Parent;
            if (properties.IsNone || properties.Tree == null) return;
            bool paragraph = change.Is(W, "pPrChange");
            List<OfficeXmlNode> current = properties.Elements().Where(child => child != change &&
                !(paragraph && child.NamespaceId == W && child.LocalName is "rPr" or "sectPr")).ToList();
            List<OfficeXmlNode> stored = change.FirstChild.Elements().ToList();
            if (current.Count != stored.Count) return;
            for (int index = 0; index < current.Count; index++) {
                if (!current[index].OuterXml().AsSpan().SequenceEqual(stored[index].OuterXml())) return;
            }
            change.Remove();
        }
    }
}
