using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using static OfficeIMO.Word.OpenXml.WordXml;

namespace OfficeIMO.Word {
    // Handles revisions within the document.
    public partial class WordDocument {

        /// <summary>
        /// Accepts the revisions that match <paramref name="filter"/>, or every revision when it is null, and returns a
        /// deterministic operation report.
        /// </summary>
        /// <param name="filter">Revisions to accept, for example <c>new WordRevisionFilter { Author = "Ann" }</c>.</param>
        public WordRevisionOperationReport AcceptRevisions(WordRevisionFilter? filter = null) {
            return ApplyRevisionOperation(WordRevisionOperationKind.Accept, filter ?? WordRevisionFilter.All(), scope: default);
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
        /// Rejects the revisions that match <paramref name="filter"/>, or every revision when it is null, and returns a
        /// deterministic operation report.
        /// </summary>
        /// <param name="filter">Revisions to reject, for example <c>new WordRevisionFilter { Author = "Ann" }</c>.</param>
        public WordRevisionOperationReport RejectRevisions(WordRevisionFilter? filter = null) {
            return ApplyRevisionOperation(WordRevisionOperationKind.Reject, filter ?? WordRevisionFilter.All(), scope: default);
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

            // Range markers bracket a move or a custom XML change; they go with it but are not revisions of their own.
            WordRevisionInfo[] matchedInfo = matches
                .Where(candidate => !IsRevisionRangeMarker(candidate.Element))
                .Select((candidate, index) => candidate.ToInfo(index))
                .ToArray();

            if (matches.Count != 0) MarkRevisionMutation();
            List<OfficeXmlNode> fields = FieldsBesideRevisions(matches);
            List<OfficeXmlNode> comments = matches.SelectMany(match => match.Element.DescendantElements(excludeUnknownContent: true))
                .Where(node => node.Is(W, "commentReference")).ToList();
            ResolveCandidates(operation, matches, filter);
            RestoreLinks(fields);
            // A comment goes with the text it was on.
            List<string> removed = comments.Where(node => !node.IsAttached).Select(node => node.Attribute(W, "id")).OfType<string>().Distinct().ToList();
            if (removed.Count > 0) {
                var kept = new HashSet<string?>(EnumerateRevisionStories(WordPackageView.For(this).Main!)
                    .SelectMany(story => story.Root.DescendantElements(W, "commentReference")).Select(node => node.Attribute(W, "id")));
                foreach (string id in removed.Where(id => !kept.Contains(id))) RemoveComment(id);
            }
            return new WordRevisionOperationReport(operation, matchedInfo);
        }

        // Resolve only the cloned subtree. No package writes or document-wide revision inventory.
        internal static OfficeXmlNode ResolveCellCopy(OfficeXmlNode cell, WordRevisionOperationKind operation) {
            var copy = cell.Clone(preserveMarkup: true);
            var matches = new List<RevisionCandidate>();
            CollectRevisionCandidates(new RevisionStory(copy, default, string.Empty), matches);
            ResolveCandidates(operation, matches, WordRevisionFilter.All(), copy);
            return copy;
        }

        private static void ResolveCandidates(WordRevisionOperationKind operation, List<RevisionCandidate> matches,
            WordRevisionFilter filter, OfficeXmlNode scope = default) {
            var paragraphJoins = new List<OfficeXmlNode>();
            List<OfficeXmlNode> tables = ChangedTables(matches, out HashSet<OfficeXmlNode> reformatted);
            foreach (RevisionCandidate match in matches) {
                if (match.Element.Parent.Exists && match.Element.IsInside(match.Story)) {
                    ApplyRevisionOperation(operation, match, filter, paragraphJoins);
                }
            }
            foreach (OfficeXmlNode paragraph in paragraphJoins) {
                if (scope.Exists ? paragraph.IsInside(scope) : paragraph.IsAttached) RemoveParagraphMark(paragraph);
            }
            JoinSplitTables(tables, reformatted, operation == WordRevisionOperationKind.Accept);
        }

        /// <summary>Whether any part that can hold a tracked change holds one.</summary>
        internal bool HasTrackedRevisions() {
            WordPartView? mainPart = WordPackageView.For(this).Main;
            if (mainPart == null) return false;
            foreach (RevisionStory story in EnumerateRevisionStories(mainPart)) {
                foreach (OfficeXmlNode element in story.Root.DescendantElements(excludeUnknownContent: true)) {
                    if (TryGetResolvableRevision(element, out _)) return true;
                }
            }

            return false;
        }

        /// <summary>
        /// Every tracked change in the parts that can hold one: the body, headers, footers, notes, comments, style
        /// definitions and numbering definitions. Previous properties stored inside a property change are not live
        /// content, so marks inside them are left to the change that holds them.
        /// </summary>
        private List<RevisionCandidate> CollectRevisionCandidates() {
            SettleFormattingRevisions();
            WordPartView mainPart = WordPackageView.For(this).Main
                ?? throw new InvalidOperationException("MainDocumentPart is missing.");
            var candidates = new List<RevisionCandidate>();

            foreach (RevisionStory story in EnumerateRevisionStories(mainPart)) {
                CollectRevisionCandidates(story, candidates);
            }
            return candidates;
        }

        private static void CollectRevisionCandidates(RevisionStory story, List<RevisionCandidate> candidates) {
            foreach (OfficeXmlNode element in story.Root.DescendantElements(excludeUnknownContent: true)) {
                if (TryGetResolvableRevision(element, out var type) && !IsInsidePropertyChange(element, story.Root)) {
                    candidates.Add(new RevisionCandidate(element, type, story.LocationKind, story.PartUri, story.Root));
                }
            }
        }

        private static IEnumerable<RevisionStory> EnumerateRevisionStories(WordPartView mainPart) {
            foreach (WordFieldInventory.NodeFieldRoot root in WordFieldInventory.EnumerateFieldRoots(mainPart)) {
                yield return new RevisionStory(root.Root, MapLocationKind(root.LocationKind), root.PartUri);
            }

            if (PartRoot(WordPackageView.CommentsRelationshipType, "comments") is { } comments) yield return comments;
            if (PartRoot(WordPackageView.StylesRelationshipType, "styles") is { } styles) yield return styles;
            if (PartRoot(WordPackageView.StylesWithEffectsRelationshipType, "styles") is { } stylesWithEffects) yield return stylesWithEffects;
            if (PartRoot(WordPackageView.NumberingRelationshipType, "numbering") is { } numbering) yield return numbering;

            RevisionStory? PartRoot(string relationshipType, string rootName) {
                WordPartView? part = mainPart.FirstPart(relationshipType);
                OfficeXmlNode root = part?.RootNamed(W, rootName) ?? default;
                if (root.IsNone) return null;
                WordReviewLocationKind kind = rootName switch {
                    "comments" => WordReviewLocationKind.Comment,
                    "styles" => WordReviewLocationKind.Styles,
                    _ => WordReviewLocationKind.Numbering
                };
                return new RevisionStory(root, kind, part!.PartName);
            }
        }

        private readonly struct RevisionStory {
            internal RevisionStory(OfficeXmlNode root, WordReviewLocationKind locationKind, string partUri) {
                Root = root;
                LocationKind = locationKind;
                PartUri = partUri;
            }

            internal OfficeXmlNode Root { get; }
            internal WordReviewLocationKind LocationKind { get; }
            internal string PartUri { get; }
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

            internal DateTimeOffset? DateTime => OfficeIMO.Core.Internal.OfficeTimestamp.Parse(GetWordprocessingAttribute(Element, "date"));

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
