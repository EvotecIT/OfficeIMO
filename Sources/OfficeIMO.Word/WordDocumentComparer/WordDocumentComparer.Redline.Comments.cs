using System.Runtime.CompilerServices;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    // Comments of the source that the target no longer has. Word's compare keeps the comments of both documents, so a
    // comment on text that was deleted, changed or left as it was still shows in the redline. The comment is copied into
    // the target's comments part under a new id and its range and reference go where the source had them.
    public static partial class WordDocumentComparer {
        private static readonly ConditionalWeakTable<OfficeXmlTree, CarriedComments> CarriedCommentState = new();

        /// <summary>Starts carrying the source's comments into <paramref name="document"/>, the redline being written.</summary>
        private static void BeginCarryingComments(WordPackageView source, WordPackageView target, WordDocument document) {
            OfficeXmlNode sourceComments = source.Main?.FirstPart(WordPackageView.CommentsRelationshipType)?.RootNamed(W, "comments") ?? default;
            if (sourceComments.IsNone || !sourceComments.Children(W, "comment").ToList().Any() ||
                target.Main?.Root.Tree is not { } tree) {
                return;
            }

            OfficeXmlNode targetComments = target.Main.FirstPart(WordPackageView.CommentsRelationshipType)?.RootNamed(W, "comments") ?? default;
            CarriedCommentState.Remove(tree);
            OfficeXmlNode sourceExtensions = source.Main?.FirstPart(WordPackageView.CommentsExtendedRelationshipType)?.Root ?? default;
            CarriedCommentState.Add(tree, new CarriedComments(sourceComments, sourceExtensions, targetComments, () => WordComment.GetCommentRoot(document, extended: false, create: true),
                WordPackageView.OwnedPartContaining(sourceComments), document));
        }

        private static CarriedComments? CommentStateFor(WordPartView? targetPart) =>
            targetPart?.Package.Main?.Root.Tree is { } tree && CarriedCommentState.TryGetValue(tree, out CarriedComments? state) ? state : null;

        /// <summary>
        /// Keeps a comment marker of a deleted copy when its comment is carried, under the comment's new id. Returns false
        /// when the marker is to be dropped.
        /// </summary>
        private static bool CarryCommentMarker(OfficeXmlNode marker, WordPartView? targetPart) {
            if (CommentStateFor(targetPart) is not { } state || marker.Attribute(W, "id") is not { Length: > 0 } sourceId ||
                state.Resolve(sourceId) is not { } id || !state.Place(marker.LocalName, id)) {
                return false;
            }

            marker.SetAttribute(W, "id", id);
            return true;
        }

        private static bool IsCommentMarker(OfficeXmlNode element) =>
            element.NamespaceId == W && element.LocalName is "commentRangeStart" or "commentRangeEnd" or "commentReference";

        /// <summary>A run holding only a comment reference, its properties and any saved page break marker.</summary>
        private static bool IsCommentReferenceRun(OfficeXmlNode node) {
            if (!node.Is(W, "r")) return false;
            bool reference = false;
            foreach (OfficeXmlNode child in node.Children()) {
                if (child.Is(W, "rPr") || child.Is(W, "lastRenderedPageBreak")) continue;
                if (!child.Is(W, "commentReference")) return false;
                reference = true;
            }
            return reference;
        }

        /// <summary>
        /// Copies the comment markers of <paramref name="sourceParagraph"/> whose comments are carried into
        /// <paramref name="targetParagraph"/>, at the words they were at; a marker whose place isn't between two runs there goes
        /// before the content (a range start) or after it. Both can also be the content of an inline content control.
        /// </summary>
        private static void CarryParagraphComments(OfficeXmlNode sourceParagraph, OfficeXmlNode targetParagraph) {
            WordPartView? targetPart = WordPackageView.OwnedPartContaining(targetParagraph);
            if (CommentStateFor(targetPart) is null) return;

            OfficeXmlNode firstContent = targetParagraph.Children().ToList().FirstOrDefault(child => !child.Is(W, "pPr"));
            var ends = new List<OfficeXmlNode>();
            var placed = new List<OfficeXmlNode>();
            bool afterContent = false;
            var startedAfterContent = new HashSet<string>(StringComparer.Ordinal);
            int offset = 0;
            // A place inside a run is only certain when the redline has all of the source's text.
            bool sameText = SourceTextLength(sourceParagraph, sourceParagraph) == SourceTextLength(targetParagraph, targetParagraph);
            List<OfficeXmlNode> content = sourceParagraph.Children().ToList();
            for (int index = 0; index < content.Count; index++) {
                OfficeXmlNode child = content[index];
                OfficeXmlNode marker = child.Is(W, "commentRangeStart") || child.Is(W, "commentRangeEnd") ? child
                    : IsCommentReferenceRun(child) ? child.Child(W, "commentReference") : default;
                if (marker.IsNone) {
                    afterContent |= !child.Is(W, "pPr") && HasVisibleContent(child);
                    offset += SourceTextLength(child, sourceParagraph);
                    continue;
                }

                OfficeXmlNode copy = ImportWordDiffElement(targetParagraph, marker.Is(W, "commentReference") ? child : marker);
                OfficeXmlNode copiedMarker = copy.Is(W, "r") ? copy.Child(W, "commentReference") : copy;
                if (!CarryCommentMarker(copiedMarker, targetPart)) continue;
                // A marker with nothing before it in its paragraph stays first: Word shows a comment whose range ends
                // there without a balloon, and its compare keeps the range and the reference where they were.
                bool start = copy.Is(W, "commentRangeStart");
                // A comment that starts after all of the content is on what follows, so its other markers stay behind its start.
                string id = marker.Attribute(W, "id") ?? string.Empty;
                if (start && offset > 0 && !content.Skip(index + 1).Any(node => HasVisibleContent(node) || SourceTextLength(node, sourceParagraph) > 0)) startedAfterContent.Add(id);
                bool atEnd = startedAfterContent.Contains(id);
                if (!atEnd && offset > 0 && PlaceAtSourceText(copy, targetParagraph, offset, before: start, placed, mayDivide: sameText)) {
                    placed.Add(copy);
                    continue;
                }
                if (!atEnd && (start || !afterContent)) targetParagraph.InsertBefore(copy, firstContent);
                else ends.Add(copy);
            }
            foreach (OfficeXmlNode end in ends) targetParagraph.Append(end);
        }

        /// <summary>The length of the source document's text in <paramref name="node"/>: what a paragraph of the redline inserts doesn't count.</summary>
        private static int SourceTextLength(OfficeXmlNode node, OfficeXmlNode paragraph) {
            int length = 0;
            if (!paragraph.Is(W, "p")) paragraph = AncestorW(paragraph, "p");
            foreach (OfficeXmlNode element in node.DescendantElements(excludeUnknownContent: false).Prepend(node)) {
                if (element.NamespaceId != W || !element.Parent.Is(W, "r")) continue;
                int size = element.LocalName is "t" or "delText" ? element.InnerText.Length : element.LocalName is "tab" or "br" or "sym" ? 1 : 0;
                if (size > 0 && AncestorW(element, "p") == paragraph && AncestorW(element, "ins").IsNone) length += size;
            }
            return length;
        }

        /// <summary>
        /// Puts a source marker into a paragraph of the redline after <paramref name="offset"/> characters of the source's text:
        /// a range start before what follows, anything else right after what comes before, inside its deletion.
        /// </summary>
        private static bool PlaceAtSourceText(OfficeXmlNode marker, OfficeXmlNode paragraph, int offset, bool before, List<OfficeXmlNode> placed, bool mayDivide) {
            OfficeXmlNode last = default;
            foreach (OfficeXmlNode run in paragraph.DescendantElements(W, "r").ToList()) {
                int length = SourceTextLength(run, paragraph);
                if (length == 0) continue;
                if (offset == 0) {
                    if (!before) break;
                    OfficeXmlNode next = run.Parent.Is(W, "del") && run.PreviousSibling.IsNone ? run.Parent : run;
                    next.Parent.InsertBefore(marker, next);
                    return true;
                }
                if (offset < length) {
                    // One deletion can hold more text than the comment is on.
                    OfficeXmlNode rest = mayDivide && run.Parent.Is(W, "del") ? SplitDeletedRun(run, offset) : default;
                    if (rest.IsNone) return false;
                    rest.Parent.InsertBefore(marker, rest);
                    return true;
                }
                offset -= length;
                last = run;
            }
            if (offset != 0 || last.IsNone || before) return false;
            while (placed.Contains(last.NextSibling)) last = last.NextSibling;
            last.InsertAfterSelf(marker);
            return true;
        }

        /// <summary>Moves the text after <paramref name="offset"/> characters of a deleted run of plain text to a run after it, which is returned.</summary>
        private static OfficeXmlNode SplitDeletedRun(OfficeXmlNode run, int offset) {
            List<OfficeXmlNode> content = run.Children().ToList().Where(child => !child.Is(W, "rPr")).ToList();
            if (content.Count != 1 || !content[0].Is(W, "delText")) return default;
            string text = content[0].InnerText;
            // Both halves of a surrogate pair stay together.
            if (char.IsLowSurrogate(text[offset])) return default;
            OfficeXmlNode rest = run.InsertAfterSelf(run.Clone());
            foreach ((OfficeXmlNode part, string value) in new[] { (content[0], text.Substring(0, offset)), (rest.Child(W, "delText"), text.Substring(offset)) }) {
                part.SetInnerText(value);
                part.SetAttribute(OfficeXmlNamespaces.Xml, "space", "preserve");
            }
            return rest;
        }

        /// <summary>
        /// Puts the end and the reference of a comment inside the insertion or deletion that holds all of its text, as Word
        /// does, so the comment goes with the text. A comment on text that stays, or one both documents have, isn't tracked.
        /// What the other document has in its place isn't part of the comment's text.
        /// </summary>
        private static void TrackCommentsWithTheirText(WordPackageView target, CarriedComments? carried, WordComparisonOptions options) {
            if (target.Main is not { } main) return;
            var roots = new List<OfficeXmlNode> { main.Root };
            foreach (string type in new[] { WordPackageView.FootnotesRelationshipType, WordPackageView.EndnotesRelationshipType }) {
                if (main.FirstPart(type) is { } notes && !notes.Root.IsNone) roots.Add(notes.Root);
            }
            foreach (OfficeXmlNode root in roots) {
                // The kind of change around the text of each comment: null before any text, empty for text that isn't one change.
                var open = new Dictionary<string, string?>(StringComparer.Ordinal);
                var closed = new Dictionary<string, string?>(StringComparer.Ordinal);
                var references = new List<(OfficeXmlNode Run, string Id, string Kind)>();
                foreach (OfficeXmlNode element in root.DescendantElements(excludeUnknownContent: false)) {
                    if (IsCommentMarker(element)) {
                        if (element.Attribute(W, "id") is not { } id) continue;
                        if (element.Is(W, "commentRangeStart")) {
                            open[id] = null;
                        } else if (element.Is(W, "commentRangeEnd")) {
                            if (open.TryGetValue(id, out string? kind)) closed[id] = kind;
                            open.Remove(id);
                        } else if (closed.TryGetValue(id, out string? kind) && kind is "ins" or "del" && IsCommentReferenceRun(element.Parent) &&
                                   RevisionKind(element.Parent).Length == 0 && carried?.IsInBothDocuments(id) != true) {
                            references.Add((element.Parent, id, kind));
                        }
                    } else if (open.Count > 0 && element.Is(W, "r") && !IsCommentReferenceRun(element) && element.Children().ToList().Any(HasVisibleContent)) {
                        string kind = RevisionKind(element);
                        foreach (string id in open.Keys.ToList()) {
                            if (kind == (carried?.IsCarried(id) == true ? "ins" : "del")) continue;
                            open[id] = open[id] is { } known && known != kind ? string.Empty : kind;
                        }
                    }
                }

                foreach ((OfficeXmlNode run, string id, string kind) in references) {
                    var markers = new List<OfficeXmlNode> { run };
                    OfficeXmlNode previous = run.PreviousSibling;
                    if (previous.Is(W, "commentRangeEnd") && previous.Attribute(W, "id") == id) {
                        markers.Insert(0, previous);
                        previous = previous.PreviousSibling;
                    }
                    if (!previous.Is(W, kind)) {
                        // The text can end in the paragraph or table before. Anywhere else the reference isn't where it ends.
                        while (previous.Exists && (previous.Is(W, "pPr") || previous.Is(W, "commentRangeStart") || previous.Is(W, "commentRangeEnd"))) previous = previous.PreviousSibling;
                        if (previous.Exists || !run.Parent.Is(W, "p")) continue;
                        previous = run.Parent.InsertBefore(run.CreateElement(W, kind), markers[0]);
                        SetRevisionAttributes(previous, options.RevisionAuthor, options.RevisionDate ?? DateTimeOffset.UtcNow);
                    }
                    foreach (OfficeXmlNode marker in markers) run.Tree!.MoveWithLeadingMarkup(marker.Node, previous.Node, OfficeXmlTree.NoNode);
                }
            }

            static string RevisionKind(OfficeXmlNode node) {
                for (OfficeXmlNode parent = node.Parent; parent.Exists && !parent.Is(W, "p"); parent = parent.Parent) {
                    if (IsRevisionElement(parent)) return parent.LocalName;
                }
                return string.Empty;
            }
        }

        /// <summary>Whether a paragraph child holds something shown: text, a tab, a symbol, a picture or an object.</summary>
        private static bool HasVisibleContent(OfficeXmlNode node) =>
            node.DescendantElements(excludeUnknownContent: false).Prepend(node).Any(element => element.NamespaceId == W &&
                (element.LocalName is "t" or "delText" ? element.InnerText.Length > 0 : element.LocalName is "tab" or "sym" or "drawing" or "object" or "pict"));

        /// <summary>
        /// Carries the comments of source paragraphs that were left as they are onto the target paragraph each was matched
        /// with, and those of table cell paragraphs onto the target cell paragraph with the same text.
        /// </summary>
        private static void CarryUnchangedParagraphComments(
            WordPackageView source,
            WordPackageView target,
            IReadOnlyList<RedlineParagraphEntry> sourceParagraphs,
            Func<RedlineParagraphEntry, RedlineParagraphEntry?> matchedTarget) {
            if (CommentStateFor(target.Main) is null) return;

            foreach (RedlineParagraphEntry sourceEntry in sourceParagraphs) {
                if (HasCommentMarkers(sourceEntry.Paragraph) && matchedTarget(sourceEntry) is { } targetEntry) {
                    CarryParagraphComments(sourceEntry.Paragraph, targetEntry.Paragraph);
                }
            }

            // Cell paragraphs aren't in the paragraph lists. Pair them through their rows: a row with the same text first,
            // the n-th of that text in the source with the n-th in the target; then a row left over with the row left
            // over at the same place in the same table. Cells pair by position, and paragraphs by equal text, in order; a
            // paragraph whose text changed takes the one at its place. A row the target removed has no partner, so its
            // comments aren't put on another row.
            List<(int Table, int Row, OfficeXmlNode Node)> sourceRows = TableRows(source.Main);
            List<(int Table, int Row, OfficeXmlNode Node)> targetRows = TableRows(target.Main);
            var byText = new Dictionary<string, Queue<OfficeXmlNode>>(StringComparer.Ordinal);
            foreach ((int _, int _, OfficeXmlNode row) in targetRows) {
                string text = RowText(row);
                if (!byText.TryGetValue(text, out Queue<OfficeXmlNode>? queue)) byText[text] = queue = new Queue<OfficeXmlNode>();
                queue.Enqueue(row);
            }
            var pairs = new Dictionary<OfficeXmlNode, OfficeXmlNode>();
            var taken = new HashSet<OfficeXmlNode>();
            foreach ((int _, int _, OfficeXmlNode row) in sourceRows) {
                if (byText.TryGetValue(RowText(row), out Queue<OfficeXmlNode>? queue) && queue.Count > 0) {
                    OfficeXmlNode match = queue.Dequeue();
                    pairs[row] = match;
                    taken.Add(match);
                }
            }
            var byPlace = targetRows.GroupBy(row => (row.Table, row.Row)).ToDictionary(group => group.Key, group => group.First().Node);
            foreach ((int table, int index, OfficeXmlNode row) in sourceRows) {
                if (pairs.ContainsKey(row) || !byPlace.TryGetValue((table, index), out OfficeXmlNode match) || taken.Contains(match)) continue;
                pairs[row] = match;
                taken.Add(match);
            }

            foreach (KeyValuePair<OfficeXmlNode, OfficeXmlNode> pair in pairs) {
                List<OfficeXmlNode> sourceCells = pair.Key.Children(W, "tc").ToList();
                List<OfficeXmlNode> targetCells = pair.Value.Children(W, "tc").ToList();
                for (int cell = 0; cell < sourceCells.Count && cell < targetCells.Count; cell++) {
                    List<OfficeXmlNode> sourceParagraphsOfCell = sourceCells[cell].Children(W, "p").ToList();
                    List<OfficeXmlNode> targetParagraphsOfCell = targetCells[cell].Children(W, "p").ToList();
                    if (targetParagraphsOfCell.Count == 0 || !sourceParagraphsOfCell.Any(HasCommentMarkers)) continue;
                    var matches = new int[sourceParagraphsOfCell.Count];
                    int next = 0;
                    for (int index = 0; index < sourceParagraphsOfCell.Count; index++) {
                        string text = sourceParagraphsOfCell[index].InnerText;
                        matches[index] = targetParagraphsOfCell.FindIndex(next, candidate => string.Equals(candidate.InnerText, text, StringComparison.Ordinal));
                        if (matches[index] >= 0) next = matches[index] + 1;
                    }
                    for (int index = 0; index < sourceParagraphsOfCell.Count; index++) {
                        if (!HasCommentMarkers(sourceParagraphsOfCell[index])) continue;
                        int match = matches[index] >= 0 ? matches[index] : Math.Min(index, targetParagraphsOfCell.Count - 1);
                        CarryParagraphComments(sourceParagraphsOfCell[index], targetParagraphsOfCell[match]);
                    }
                }
            }

            // A range start or end between paragraphs or after a table goes next to the target's counterpart of the block
            // beside it, so the range keeps its shape.
            OfficeXmlNode sourceBody = BodyOf(source.Main);
            if (sourceBody.IsNone) return;
            var paragraphEntries = new Dictionary<OfficeXmlNode, RedlineParagraphEntry>();
            foreach (RedlineParagraphEntry entry in sourceParagraphs) paragraphEntries[entry.Paragraph] = entry;
            OfficeXmlNode Counterpart(OfficeXmlNode block) {
                if (block.Is(W, "p")) return paragraphEntries.TryGetValue(block, out RedlineParagraphEntry? entry) && matchedTarget(entry) is { } targetEntry ? targetEntry.Paragraph : default;
                if (!block.Is(W, "tbl")) return default;
                foreach (OfficeXmlNode row in block.Children(W, "tr").ToList()) {
                    if (pairs.TryGetValue(row, out OfficeXmlNode targetRow) && targetRow.Parent.Is(W, "tbl")) return targetRow.Parent;
                }
                return default;
            }
            foreach (OfficeXmlNode marker in sourceBody.Children().ToList()) {
                if (!marker.Is(W, "commentRangeStart") && !marker.Is(W, "commentRangeEnd")) continue;
                OfficeXmlNode before = marker.PreviousSibling;
                while (before.Exists && !before.Is(W, "p") && !before.Is(W, "tbl")) before = before.PreviousSibling;
                OfficeXmlNode after = marker.NextSibling;
                while (after.Exists && !after.Is(W, "p") && !after.Is(W, "tbl")) after = after.NextSibling;
                // After a block the target doesn't have, such as a deleted table, the block's copy takes the marker.
                OfficeXmlNode previousTarget = before.Exists ? Counterpart(before) : default;
                OfficeXmlNode nextTarget = before.Exists || !after.Exists ? default : Counterpart(after);
                if (!previousTarget.Exists && !nextTarget.Exists) continue;
                OfficeXmlNode anchor = previousTarget.Exists ? previousTarget : nextTarget;
                OfficeXmlNode copy = ImportWordDiffElement(anchor, marker);
                if (!CarryCommentMarker(copy, target.Main)) continue;
                if (previousTarget.Exists) anchor.Parent.InsertBefore(copy, anchor.NextSibling);
                else anchor.Parent.InsertBefore(copy, anchor);
            }
        }

        /// <summary>The rows of the part's tables, with the table's place among them and the row's place in its table.</summary>
        private static List<(int Table, int Row, OfficeXmlNode Node)> TableRows(WordPartView? part) {
            var rows = new List<(int, int, OfficeXmlNode)>();
            if (part == null || part.Root.IsNone) return rows;
            int table = 0;
            foreach (OfficeXmlNode element in part.Root.DescendantElements(excludeUnknownContent: false).Where(element => element.Is(W, "tbl")).ToList()) {
                int row = 0;
                foreach (OfficeXmlNode node in element.Children(W, "tr").ToList()) rows.Add((table, row++, node));
                table++;
            }
            return rows;
        }

        private static string RowText(OfficeXmlNode row) =>
            string.Join("\u001e", row.Children(W, "tc").ToList().Select(static cell => cell.InnerText));

        private static bool HasCommentMarkers(OfficeXmlNode paragraph) =>
            paragraph.Children().ToList().Any(child => IsCommentMarker(child) || IsCommentReferenceRun(child));

        /// <summary>
        /// Drops what can't stand of the carried comments once every story is written: a carried comment no reference
        /// points at, and a range missing its other end.
        /// </summary>
        private static void FinishCarryingComments(WordPackageView target, WordComparisonOptions options) {
            if (target.Main?.Root.Tree is not { } tree) return;
            if (!CarriedCommentState.TryGetValue(tree, out CarriedComments? state)) {
                TrackCommentsWithTheirText(target, carried: null, options);
                return;
            }
            CarriedCommentState.Remove(tree);
            var roots = new List<OfficeXmlNode> { target.Main.Root };
            foreach (string type in new[] { WordPackageView.FootnotesRelationshipType, WordPackageView.EndnotesRelationshipType }) {
                if (target.Main.FirstPart(type) is { } notes && !notes.Root.IsNone) roots.Add(notes.Root);
            }
            state.RemoveIncomplete(roots);
            state.CarryThreads();
            TrackCommentsWithTheirText(target, state, options);
        }

        private sealed class CarriedComments {
            private readonly Dictionary<string, OfficeXmlNode> _sourceComments = new(StringComparer.Ordinal);
            // How many comments of each author and text the target has; each one stands for one source comment.
            private readonly Dictionary<string, string> _targetComments = new(StringComparer.Ordinal);
            private readonly Dictionary<string, int> _targetSignatures = new(StringComparer.Ordinal);
            private readonly Func<OfficeXmlNode> _targetRoot;
            private readonly WordPartView? _sourcePart;
            private readonly WordDocument _document;
            private readonly Dictionary<string, string?> _ids = new(StringComparer.Ordinal);
            private readonly Dictionary<string, OfficeXmlNode> _copies = new(StringComparer.Ordinal);
            private readonly HashSet<string> _placed = new(StringComparer.Ordinal);
            // The source's reply links and done flags, by the paragraph id that names a comment.
            private readonly Dictionary<string, OfficeXmlNode> _sourceExtensions = new(StringComparer.OrdinalIgnoreCase);
            private readonly Dictionary<string, string> _sourceIdsOfCopies = new(StringComparer.Ordinal);
            private readonly HashSet<string> _removed = new(StringComparer.Ordinal);
            private int _nextId;

            internal CarriedComments(OfficeXmlNode sourceComments, OfficeXmlNode sourceExtensions, OfficeXmlNode targetComments, Func<OfficeXmlNode> targetRoot, WordPartView? sourcePart, WordDocument document) {
                _targetRoot = targetRoot;
                if (sourceExtensions.Exists) {
                    foreach (OfficeXmlNode extension in sourceExtensions.Children().ToList().Where(static child => child.LocalName == "commentEx")) {
                        if (extension.Attr(WordXml.W15, "paraId") is { Length: > 0 } paraId && !_sourceExtensions.ContainsKey(paraId)) _sourceExtensions.Add(paraId, extension);
                    }
                }
                _sourcePart = sourcePart;
                _document = document;
                foreach (OfficeXmlNode comment in sourceComments.Children(W, "comment")) {
                    if (comment.Attribute(W, "id") is { } id && !_sourceComments.ContainsKey(id)) _sourceComments.Add(id, comment);
                }
                if (targetComments.IsNone) return;
                foreach (OfficeXmlNode comment in targetComments.Children(W, "comment")) {
                    string signature = Signature(comment);
                    if (comment.Attribute(W, "id") is { } targetId) _targetComments[targetId] = signature;
                    _targetSignatures[signature] = _targetSignatures.TryGetValue(signature, out int count) ? count + 1 : 1;
                    if (int.TryParse(comment.Attribute(W, "id"), System.Globalization.NumberStyles.Integer,
                            System.Globalization.CultureInfo.InvariantCulture, out int id) && id >= _nextId) {
                        _nextId = id + 1;
                    }
                }
            }

            /// <summary>Whether the target's comment <paramref name="id"/> is one the source has too.</summary>
            internal bool IsInBothDocuments(string id) =>
                _targetComments.TryGetValue(id, out string? signature) && _sourceComments.Values.Any(comment => Signature(comment) == signature);

            /// <summary>Whether the redline's comment <paramref name="id"/> was copied from the source.</summary>
            internal bool IsCarried(string id) => _copies.ContainsKey(id);

            /// <summary>The new id of a source comment the target doesn't have, copying it on first use; null otherwise.</summary>
            internal string? Resolve(string sourceId) {
                if (_ids.TryGetValue(sourceId, out string? known)) return known;
                string? id = null;
                if (_sourceComments.TryGetValue(sourceId, out OfficeXmlNode comment) && !TakeTargetComment(Signature(comment))) {
                    OfficeXmlNode root = _targetRoot();
                    if (!root.IsNone) {
                        id = (_nextId++).ToString(System.Globalization.CultureInfo.InvariantCulture);
                        OfficeXmlNode copy = root.Append(ImportWordDiffElement(root, comment));
                        copy.SetAttribute(W, "id", id);
                        // Paragraph ids are unique in a document, and relationship ids name the source's parts: each is
                        // copied to the target's comments part, or dropped when it can't be.
                        WordPartView? targetPart = WordPackageView.OwnedPartContaining(root);
                        foreach (OfficeXmlNode element in copy.DescendantElements(excludeUnknownContent: false).Prepend(copy).ToList()) {
                            foreach (OfficeXmlAttribute attribute in element.Attributes().ToList()) {
                                if (attribute.NamespaceUri == WordXml.W14 && attribute.LocalName is "paraId" or "textId") {
                                    element.RemoveAttribute(copy.Tree!.Namespaces.GetId(WordXml.W14, out _), attribute.LocalName);
                                } else if (attribute.NamespaceUri == OfficeRelationshipNamespace) {
                                    string? copied = _sourcePart != null && targetPart != null && !string.IsNullOrWhiteSpace(attribute.Value)
                                        ? CopyRelationship(_sourcePart, targetPart, attribute.Value)
                                        : null;
                                    element.RemoveAttribute(OfficeXmlNamespaces.Relationships, attribute.LocalName);
                                    if (copied != null) element.SetAttribute(OfficeXmlNamespaces.Relationships, attribute.LocalName, copied);
                                }
                            }
                        }
                        // Drawings in the comment get ids the target doesn't use.
                        WordDrawingIdAllocator.Reassign(_document, copy);
                        if (targetPart != null) RefreshClonedVmlIds(targetPart.Package, copy);
                        _copies.Add(id, copy);
                        _sourceIdsOfCopies.Add(id, sourceId);
                    }
                }
                _ids.Add(sourceId, id);
                return id;
            }

            private bool TakeTargetComment(string signature) {
                if (!_targetSignatures.TryGetValue(signature, out int count) || count == 0) return false;
                _targetSignatures[signature] = count - 1;
                return true;
            }

            internal HashSet<string> PrepareBoxComments(List<OfficeXmlNode> originals, List<OfficeXmlNode> boxed) {
                foreach (var paragraph in boxed) ReleaseCarriedMarkers(paragraph);
                var retained = new HashSet<string>(StringComparer.Ordinal);
                var targets = BoxMarkers(boxed, "commentReference");
                var seen = new HashSet<string>(StringComparer.Ordinal);
                foreach (var marker in BoxMarkers(originals, "commentRangeStart", "commentRangeEnd", "commentReference")) {
                    if (marker.Attribute(W, "id") is not { } sourceId || !seen.Add(sourceId) || !_sourceComments.TryGetValue(sourceId, out var comment)) continue;
                    string signature = Signature(comment);
                    foreach (var reference in targets) {
                        if (reference.Attribute(W, "id") is not { } id || !_targetComments.TryGetValue(id, out var other) ||
                            other != signature || !retained.Add(id)) continue;
                        // The comment itself is already present. Restore only its anchors
                        // in the deleted content, leaving the edited anchors in the box.
                        _ids[sourceId] = id;
                        break;
                    }
                }
                return retained;
            }

            private void ReleaseCarriedMarkers(OfficeXmlNode paragraph) {
                foreach (var marker in paragraph.DescendantElements(excludeUnknownContent: false).Where(IsCommentMarker).ToList()) {
                    if (marker.Attribute(W, "id") is not { } id || !_copies.ContainsKey(id) ||
                        !_placed.Remove(marker.LocalName + "\u001f" + id)) continue;
                    var node = marker.Is(W, "commentReference") && IsCommentReferenceRun(marker.Parent) ? marker.Parent : marker;
                    node.RemoveKeepingLeadingMarkup();
                }
            }

            /// <summary>Records a marker of a carried comment; false when one of that kind is already placed.</summary>
            internal bool Place(string kind, string id) => _placed.Add(kind + "\u001f" + id);

            /// <summary>
            /// Checks the carried comments against the markers the written stories hold, since a marker placed in a copy
            /// can still be dropped with the content around it.
            /// </summary>
            internal void RemoveIncomplete(IEnumerable<OfficeXmlNode> roots) {
                var markers = new Dictionary<string, List<OfficeXmlNode>>(StringComparer.Ordinal);
                foreach (OfficeXmlNode root in roots) {
                    foreach (OfficeXmlNode marker in root.DescendantElements(excludeUnknownContent: false)) {
                        if (!IsCommentMarker(marker) || marker.Attribute(W, "id") is not { } id || !_copies.ContainsKey(id)) continue;
                        if (!markers.TryGetValue(id, out List<OfficeXmlNode>? list)) markers[id] = list = new List<OfficeXmlNode>();
                        list.Add(marker);
                    }
                }
                foreach (KeyValuePair<string, OfficeXmlNode> copy in _copies) {
                    List<OfficeXmlNode> found = markers.TryGetValue(copy.Key, out List<OfficeXmlNode>? list) ? list : new List<OfficeXmlNode>();
                    bool referenced = found.Any(marker => marker.Is(W, "commentReference"));
                    bool ranged = found.Any(marker => marker.Is(W, "commentRangeStart")) && found.Any(marker => marker.Is(W, "commentRangeEnd"));
                    if (referenced && ranged) continue;
                    if (!referenced) {
                        copy.Value.Remove();
                        _removed.Add(copy.Key);
                    }
                    foreach (OfficeXmlNode marker in found) {
                        if (marker.Is(W, "commentReference")) {
                            if (!referenced) RemoveReference(marker);
                        } else {
                            marker.Remove();
                        }
                    }
                }
            }

            /// <summary>
            /// Gives the carried comments that are left paragraph ids of their own and the source's reply links and done
            /// flags, so a reply stays with its comment: Word draws a reply's balloon only where its comment has one.
            /// </summary>
            internal void CarryThreads() {
                if (_sourceExtensions.Count == 0) return;
                var carried = new List<(OfficeXmlNode Copy, OfficeXmlNode Extension, string SourceParaId)>();
                foreach (KeyValuePair<string, OfficeXmlNode> copy in _copies) {
                    if (_removed.Contains(copy.Key) || !_sourceComments.TryGetValue(_sourceIdsOfCopies[copy.Key], out OfficeXmlNode sourceComment) ||
                        WordComment.GetCommentIdentityParagraph(sourceComment).Attr(WordXml.W14, "paraId") is not { Length: > 0 } sourceParaId ||
                        !_sourceExtensions.TryGetValue(sourceParaId, out OfficeXmlNode extension)) {
                        continue;
                    }
                    carried.Add((copy.Value, extension, sourceParaId));
                }
                if (carried.Count == 0) return;

                OfficeXmlNode comments = _targetRoot();
                OfficeXmlNode extensions = WordComment.GetCommentRoot(_document, extended: true, create: true);
                if (comments.IsNone || extensions.IsNone) return;
                WordCommentIdentityState identities = WordCommentIdentityState.Get(_document, comments, extensions);
                var newParaIds = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                // Reading the identities can already have given a copy a paragraph id and an entry; those are kept.
                var existing = new Dictionary<string, OfficeXmlNode>(StringComparer.OrdinalIgnoreCase);
                foreach (OfficeXmlNode entry in extensions.Children().ToList()) {
                    if (entry.LocalName == "commentEx" && entry.Attr(WordXml.W15, "paraId") is { Length: > 0 } id && !existing.ContainsKey(id)) existing.Add(id, entry);
                }
                foreach ((OfficeXmlNode copy, OfficeXmlNode _, string sourceParaId) in carried) {
                    OfficeXmlNode paragraph = WordComment.GetCommentIdentityParagraph(copy);
                    string paraId = paragraph.Attr(WordXml.W14, "paraId") is { Length: > 0 } assigned ? assigned : identities.NextParagraphId();
                    WordComment.SetParagraphId(paragraph, paraId);
                    newParaIds[sourceParaId] = paraId;
                }
                foreach ((OfficeXmlNode copy, OfficeXmlNode extension, string sourceParaId) in carried) {
                    string paraId = newParaIds[sourceParaId];
                    OfficeXmlNode added = existing.TryGetValue(paraId, out OfficeXmlNode entry) ? entry : WordComment.AppendCommentExtension(extensions);
                    WordComment.SetMetadata(added, "paraId", paraId);
                    if (extension.Attr(WordXml.W15, "paraIdParent") is { Length: > 0 } parent && newParaIds.TryGetValue(parent, out string? newParent)) {
                        WordComment.SetMetadata(added, "paraIdParent", newParent);
                    }
                    if (extension.Attr(WordXml.W15, "done") is { Length: > 0 } done) WordComment.SetMetadata(added, "done", done);
                    identities.Added(copy);
                }
            }

            private static void RemoveReference(OfficeXmlNode reference) {
                OfficeXmlNode run = reference.Parent;
                reference.Remove();
                if (run.Is(W, "r") && !run.Children().ToList().Any(child => !child.Is(W, "rPr"))) run.Remove();
            }

            private static string Signature(OfficeXmlNode comment) =>
                (comment.Attribute(W, "author") ?? string.Empty) + "\u001f" + comment.InnerText;
        }
    }
}
