using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using static OfficeIMO.Word.OpenXml.WordXml;

namespace OfficeIMO.Word {
    // Handles revisions within the document.
    public partial class WordDocument {

        /// <summary>
        /// Given author name, accept all revisions by given Author.
        /// </summary>
        /// <param name="authorName">Author whose revisions should be accepted.</param>
        public void AcceptRevisions(string authorName) {
            ArgumentException.ThrowIfNullOrWhiteSpace(authorName);

            AcceptRevisions(new WordRevisionFilter { Author = authorName });
        }

        /// <summary>
        /// Accept all revisions in the document.
        /// </summary>
        public void AcceptRevisions() {
            AcceptRevisions(WordRevisionFilter.All());
        }

        /// <summary>
        /// Accepts revisions that match the provided filter and returns a deterministic operation report.
        /// </summary>
        /// <param name="filter">Filter describing revisions to accept.</param>
        public WordRevisionOperationReport AcceptRevisions(WordRevisionFilter filter) {
            return ApplyRevisionOperation(WordRevisionOperationKind.Accept, filter, scope: default);
        }

        /// <summary>
        /// Accepts revisions inside the specified paragraph.
        /// </summary>
        /// <param name="paragraph">Paragraph that scopes the operation.</param>
        /// <param name="filter">Optional additional filter.</param>
        public WordRevisionOperationReport AcceptRevisionsInParagraph(WordParagraph paragraph, WordRevisionFilter? filter = null) {
            ArgumentNullException.ThrowIfNull(paragraph);
            EnsureRevisionEditIsLive();
            return ApplyRevisionOperation(WordRevisionOperationKind.Accept, filter ?? WordRevisionFilter.All(), paragraph.ParagraphNode);
        }

        /// <summary>
        /// Converts tracked revisions into visible markup by replacing revision
        /// elements with formatted runs. Inserted text is underlined and colored
        /// blue, while deleted text is displayed with red strikethrough.
        /// </summary>
        public void ConvertRevisionsToMarkup() {
            EnsureRevisionEditIsLive();
            OfficeXmlNode body = WordInlineCollections.Body(this);
            if (body.IsNone) throw new InvalidOperationException("Document body is missing.");
            Convert("ins", deleted: false);
            Convert("del", deleted: true);

            void Convert(string localName, bool deleted) {
                foreach (OfficeXmlNode revision in body.DescendantElements(excludeUnknownContent: true)
                             .Where(node => node.Is(W, localName) && IsRunRevisionContext(node)).ToArray()) {
                    if (!revision.IsInside(body)) continue;
                    MarkRevisionMutation();
                    foreach (OfficeXmlNode run in revision.ModelChildren("r").ToArray()) {
                        if (deleted) RestoreDeletedText(run);
                        OfficeXmlNode properties = run.GetOrPrependChild(W, "rPr");
                        SetRevisionRunProperty(properties, "color").SetAttribute(W, "val", deleted ? "FF0000" : "0000FF");
                        OfficeXmlNode marker = SetRevisionRunProperty(properties, deleted ? "strike" : "u");
                        if (!deleted) marker.SetAttribute(W, "val", "single");
                        MoveReviewNode(run, revision.Parent, revision);
                    }
                    revision.RemoveKeepingLeadingMarkup(keepEmptyElementMarkup: true);
                }
            }
        }

        private static bool IsRunRevisionContext(OfficeXmlNode node) {
            OfficeXmlNode parent = node.Parent;
            while (parent.NamespaceId == Mc) parent = parent.Parent;
            // Paragraph marks and table properties also use ins/del, but only run revisions can become visible text.
            return parent.NamespaceId == W && parent.LocalName is "p" or "hyperlink" or "fldSimple" or "sdtContent" or
                "smartTag" or "customXml" or "dir" or "bdo" or "rubyBase" or "rt" or "ins" or "del" or "moveFrom" or "moveTo";
        }

        private static OfficeXmlNode SetRevisionRunProperty(OfficeXmlNode properties, string localName) {
            OfficeXmlNode previous = properties.WChild(localName);
            if (previous.Exists) previous.RemoveKeepingLeadingMarkup();
            return properties.GetOrAddChild(W, localName, WRPrView.Order);
        }

        /// <summary>
        /// Reject all revisions by given author.
        /// </summary>
        /// <param name="authorName">Author whose revisions should be rejected.</param>
        public void RejectRevisions(string authorName) {
            ArgumentException.ThrowIfNullOrWhiteSpace(authorName);

            RejectRevisions(new WordRevisionFilter { Author = authorName });
        }

        /// <summary>
        /// Reject all revisions in the document.
        /// </summary>
        public void RejectRevisions() {
            RejectRevisions(WordRevisionFilter.All());
        }

        /// <summary>
        /// Rejects revisions that match the provided filter and returns a deterministic operation report.
        /// </summary>
        /// <param name="filter">Filter describing revisions to reject.</param>
        public WordRevisionOperationReport RejectRevisions(WordRevisionFilter filter) {
            return ApplyRevisionOperation(WordRevisionOperationKind.Reject, filter, scope: default);
        }

        /// <summary>
        /// Rejects revisions inside the specified paragraph.
        /// </summary>
        /// <param name="paragraph">Paragraph that scopes the operation.</param>
        /// <param name="filter">Optional additional filter.</param>
        public WordRevisionOperationReport RejectRevisionsInParagraph(WordParagraph paragraph, WordRevisionFilter? filter = null) {
            ArgumentNullException.ThrowIfNull(paragraph);
            EnsureRevisionEditIsLive();
            return ApplyRevisionOperation(WordRevisionOperationKind.Reject, filter ?? WordRevisionFilter.All(), paragraph.ParagraphNode);
        }

        private WordRevisionOperationReport ApplyRevisionOperation(WordRevisionOperationKind operation, WordRevisionFilter filter, OfficeXmlNode scope) {
            ArgumentNullException.ThrowIfNull(filter);
            EnsureRevisionEditIsLive();

            List<RevisionCandidate> matches = CollectRevisionCandidates()
                .Where(candidate => MatchesFilter(candidate, filter))
                .Where(candidate => scope.IsNone || candidate.Element == scope || candidate.Element.IsInside(scope))
                .ToList();

            WordRevisionInfo[] matchedInfo = matches
                .Select((candidate, index) => candidate.ToInfo(index))
                .ToArray();

            if (matches.Count != 0) MarkRevisionMutation();
            foreach (RevisionCandidate match in matches) {
                if (match.Element.Parent.Exists && match.Element.IsInside(match.Story)) {
                    ApplyRevisionOperation(operation, match, filter);
                }
            }

            return new WordRevisionOperationReport(operation, matchedInfo);
        }

        private List<RevisionCandidate> CollectRevisionCandidates() {
            WordPartView mainPart = WordPackageView.For(this).Main
                ?? throw new InvalidOperationException("MainDocumentPart is missing.");
            var candidates = new List<RevisionCandidate>();

            foreach (WordFieldInventory.NodeFieldRoot root in WordFieldInventory.EnumerateFieldRoots(mainPart)) {
                WordReviewLocationKind locationKind = MapLocationKind(root.LocationKind);
                foreach (OfficeXmlNode element in root.Root.DescendantElements(excludeUnknownContent: true)) {
                    if (!TryGetWordRevision(element, out WordReviewRevisionType revisionType)) {
                        continue;
                    }

                    candidates.Add(new RevisionCandidate(element, revisionType, locationKind, root.PartUri, root.Root));
                }
            }

            return candidates;
        }

        private static bool MatchesFilter(RevisionCandidate candidate, WordRevisionFilter filter) {
            if (!string.IsNullOrWhiteSpace(filter.Author)
                && !string.Equals(candidate.Author, filter.Author, StringComparison.OrdinalIgnoreCase)) {
                return false;
            }

            if (!string.IsNullOrWhiteSpace(filter.RevisionId)
                && !string.Equals(candidate.Id, filter.RevisionId, StringComparison.Ordinal)) {
                return false;
            }

            if (filter.RevisionType != null && candidate.RevisionType != filter.RevisionType.Value) {
                return false;
            }

            if (filter.DateFrom != null && (candidate.DateTime == null || candidate.DateTime.Value < filter.DateFrom.Value)) {
                return false;
            }

            if (filter.DateTo != null && (candidate.DateTime == null || candidate.DateTime.Value > filter.DateTo.Value)) {
                return false;
            }

            if (filter.LocationKind != null && candidate.LocationKind != filter.LocationKind.Value) {
                return false;
            }

            if (!string.IsNullOrWhiteSpace(filter.PartUri)
                && !string.Equals(candidate.PartUri, filter.PartUri, StringComparison.OrdinalIgnoreCase)) {
                return false;
            }

            if (filter.IsInTable != null && candidate.IsInTable != filter.IsInTable.Value) {
                return false;
            }

            if (filter.IsInContentControl != null && candidate.IsInContentControl != filter.IsInContentControl.Value) {
                return false;
            }

            if (filter.IsInTextBox != null && candidate.IsInTextBox != filter.IsInTextBox.Value) {
                return false;
            }

            return true;
        }

        private void MarkRevisionMutation() {
            if (_ownedModel is { } model) {
                WordOwnedEdits.PrepareBodyEdit(model);
                model.MarkChanged();
            }
        }

        private void EnsureRevisionEditIsLive() {
            if (IsDisposed) throw new ObjectDisposedException(nameof(WordDocument));
        }

        private static bool TryGetWordRevision(OfficeXmlNode element, out WordReviewRevisionType type) {
            type = WordReviewRevisionType.Unknown;
            return element.NamespaceId == W && element.IsModelElement() && TryGetRevisionType(element.LocalName, out type);
        }

        private static void ApplyRevisionOperation(WordRevisionOperationKind operation, RevisionCandidate candidate, WordRevisionFilter filter) {
            bool accept = operation == WordRevisionOperationKind.Accept;
            switch (candidate.RevisionType) {
                case WordReviewRevisionType.Insertion:
                case WordReviewRevisionType.MoveTo:
                    if (accept) PromoteRevisionRuns(candidate, restoreDeletedText: false, operation, filter);
                    else candidate.Element.RemoveKeepingLeadingMarkup();
                    break;
                case WordReviewRevisionType.Deletion:
                case WordReviewRevisionType.MoveFrom:
                    if (accept && IsParagraphMarkRevision(candidate.Element)) AcceptDeletedParagraphMark(candidate.Element);
                    else if (accept) candidate.Element.RemoveKeepingLeadingMarkup();
                    else PromoteRevisionRuns(candidate, restoreDeletedText: true, operation, filter);
                    break;
                case WordReviewRevisionType.RunFormatting:
                case WordReviewRevisionType.ParagraphFormatting:
                case WordReviewRevisionType.TableFormatting:
                case WordReviewRevisionType.TableRowFormatting:
                case WordReviewRevisionType.TableCellFormatting:
                case WordReviewRevisionType.SectionFormatting:
                    if (accept) candidate.Element.RemoveKeepingLeadingMarkup();
                    else RestorePreviousProperties(candidate.Element);
                    break;
                default:
                    candidate.Element.RemoveKeepingLeadingMarkup();
                    break;
            }
        }

        private static bool IsParagraphMarkRevision(OfficeXmlNode element) =>
            element.Parent.Is(W, "rPr") && element.Parent.Parent.Is(W, "pPr") && element.Parent.Parent.Parent.Is(W, "p");

        // Accepting a deleted paragraph mark joins the paragraph to the next one, as Word does: its content moves to
        // the start of the following paragraph, which keeps its own properties. Before a table, at the end of a story
        // or on a section break nothing is joined, so only the mark's deletion is removed.
        private static void AcceptDeletedParagraphMark(OfficeXmlNode mark) {
            OfficeXmlNode paragraph = mark.Parent.Parent.Parent;
            mark.RemoveKeepingLeadingMarkup();
            OfficeXmlNode next = paragraph.NextSibling;
            // A section break's mark carries the section, which joining would lose.
            if (!next.Is(W, "p") || paragraph.Child(W, "pPr").Child(W, "sectPr").Exists) return;
            OfficeXmlNode nextProperties = next.Child(W, "pPr");
            OfficeXmlNode before = nextProperties.Exists ? nextProperties.NextSibling : next.FirstChild;
            foreach (OfficeXmlNode child in paragraph.Elements().Where(static child => !child.Is(W, "pPr")).ToArray()) {
                MoveReviewNode(child, next, before);
            }
            paragraph.Remove();
        }

        private static void PromoteRevisionRuns(RevisionCandidate candidate, bool restoreDeletedText,
            WordRevisionOperationKind operation, WordRevisionFilter filter) {
            OfficeXmlNode[] children = candidate.Element.Elements().ToArray();
            LiftRevision(candidate.Element, restoreDeletedText: false);
            foreach (OfficeXmlNode promoted in children) {
                if (restoreDeletedText) RestoreDeletedTextInRuns(promoted);

                // Finish matching nested revisions from the inside out. The original handles stay attached as their
                // parents are lifted, so the document-level scan can ignore matches that have already been finalized.
                foreach (OfficeXmlNode nested in promoted.DescendantElements(excludeUnknownContent: true).Reverse().ToArray()) {
                    FinalizeIfMatching(nested);
                }
                FinalizeIfMatching(promoted);
            }

            void FinalizeIfMatching(OfficeXmlNode element) {
                if (!element.IsInside(candidate.Story) || !TryGetWordRevision(element, out WordReviewRevisionType type)) return;
                var nested = new RevisionCandidate(element, type, candidate.LocationKind, candidate.PartUri, candidate.Story);
                if (MatchesFilter(nested, filter)) FinalizeNestedRevision(element, type, operation);
            }
        }

        private static void RestoreDeletedTextInRuns(OfficeXmlNode element) {
            if (element.Is(W, "r")) RestoreDeletedText(element);
            foreach (OfficeXmlNode run in element.DescendantElements(excludeUnknownContent: true).Where(node => node.Is(W, "r")).ToArray()) {
                RestoreDeletedText(run);
            }
        }

        private static void RestoreDeletedText(OfficeXmlNode run) {
            foreach (OfficeXmlNode deleted in run.DescendantElements(excludeUnknownContent: true).Where(node => node.Is(W, "delText")).ToArray()) {
                OfficeXmlNode restored = deleted.Parent.CreateElement(W, "t");
                restored.SetInnerText(deleted.InnerText);
                if (deleted.Attribute(Xml, "space") is { } space) restored.SetAttribute(Xml, "space", space);
                deleted.InsertAfterSelf(restored);
                deleted.RemoveKeepingLeadingMarkup();
            }
        }

        private static void FinalizeNestedRevision(OfficeXmlNode revision, WordReviewRevisionType type, WordRevisionOperationKind operation) {
            bool accept = operation == WordRevisionOperationKind.Accept;
            switch (type) {
                case WordReviewRevisionType.Insertion:
                case WordReviewRevisionType.MoveTo:
                    if (accept) LiftRevision(revision, restoreDeletedText: false);
                    else revision.RemoveKeepingLeadingMarkup();
                    break;
                case WordReviewRevisionType.Deletion:
                case WordReviewRevisionType.MoveFrom:
                    if (accept) revision.RemoveKeepingLeadingMarkup();
                    else LiftRevision(revision, restoreDeletedText: true);
                    break;
                default:
                    if (accept) revision.RemoveKeepingLeadingMarkup();
                    else RestorePreviousProperties(revision);
                    break;
            }
        }

        private static void LiftRevision(OfficeXmlNode revision, bool restoreDeletedText) {
            if (restoreDeletedText) RestoreDeletedTextInRuns(revision);
            revision.Tree?.UnwrapElement(revision.Node);
        }

        private static void RestorePreviousProperties(OfficeXmlNode revision) {
            OfficeXmlNode container = revision.Parent;
            if (container.IsNone) return;
            OfficeXmlNode previous = revision.FirstChild;
            foreach (OfficeXmlNode child in container.Elements().Where(child => child != revision).ToArray()) child.RemoveKeepingLeadingMarkup();
            foreach (OfficeXmlNode child in revision.Elements().Where(child => child != previous).ToArray()) child.RemoveKeepingLeadingMarkup();
            if (previous.Exists) LiftRevision(previous, restoreDeletedText: false);
            LiftRevision(revision, restoreDeletedText: false);
        }

        private static void MoveReviewNode(OfficeXmlNode node, OfficeXmlNode destination, OfficeXmlNode before = default) {
            if (node.Tree is { } tree && ReferenceEquals(tree, destination.Tree)) {
                tree.MoveWithLeadingMarkup(node.Node, destination.Node, before.Node);
            } else {
                node.Remove();
                destination.InsertBefore(node, before);
            }
        }

        private sealed class RevisionCandidate {
            internal RevisionCandidate(OfficeXmlNode element, WordReviewRevisionType revisionType, WordReviewLocationKind locationKind, string partUri, OfficeXmlNode story) {
                Element = element;
                RevisionType = revisionType;
                LocationKind = locationKind;
                PartUri = partUri;
                Story = story;
            }

            internal OfficeXmlNode Element { get; }
            internal OfficeXmlNode Story { get; }

            internal WordReviewRevisionType RevisionType { get; }

            internal WordReviewLocationKind LocationKind { get; }

            internal string PartUri { get; }

            internal string ElementName => Element.LocalName;

            internal string? Id => GetWordprocessingAttribute(Element, "id");

            internal string? Author => GetWordprocessingAttribute(Element, "author");

            internal DateTime? DateTime => ParseDate(GetWordprocessingAttribute(Element, "date"));

            internal bool IsInTable => WordDocument.IsInTable(Element);

            internal bool IsInContentControl => WordDocument.IsInContentControl(Element);

            internal bool IsInTextBox => WordDocument.IsInTextBox(Element);

            internal WordRevisionInfo ToInfo(int index) {
                return new WordRevisionInfo(
                    index: index,
                    revisionType: RevisionType,
                    elementName: ElementName,
                    id: Id,
                    author: Author,
                    dateTime: DateTime,
                    affectedText: ReadReviewText(Element),
                    locationText: GetLocationText(Element),
                    locationKind: LocationKind,
                    partUri: PartUri,
                    isInTable: IsInTable,
                    isInContentControl: IsInContentControl,
                    isInTextBox: IsInTextBox,
                    documentOrder: GetReviewDocumentOrder(LocationKind, index));
            }
        }
    }
}
