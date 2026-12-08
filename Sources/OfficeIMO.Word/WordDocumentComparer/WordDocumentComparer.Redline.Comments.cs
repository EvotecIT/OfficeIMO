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
            CarriedCommentState.Add(tree, new CarriedComments(sourceComments, targetComments, () => WordComment.GetCommentRoot(document, extended: false, create: true),
                WordPackageView.OwnedPartContaining(sourceComments)));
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

        /// <summary>A run holding only a comment reference (and its properties).</summary>
        private static bool IsCommentReferenceRun(OfficeXmlNode node) {
            if (!node.Is(W, "r")) return false;
            bool reference = false;
            foreach (OfficeXmlNode child in node.Children()) {
                if (child.Is(W, "rPr")) continue;
                if (!child.Is(W, "commentReference")) return false;
                reference = true;
            }
            return reference;
        }

        /// <summary>
        /// Copies the comment markers of <paramref name="sourceParagraph"/> whose comments are carried into
        /// <paramref name="targetParagraph"/>: range starts before its content, range ends and references after it.
        /// </summary>
        private static void CarryParagraphComments(OfficeXmlNode sourceParagraph, OfficeXmlNode targetParagraph) {
            WordPartView? targetPart = WordPackageView.OwnedPartContaining(targetParagraph);
            if (CommentStateFor(targetPart) is null) return;

            OfficeXmlNode firstContent = targetParagraph.Children().ToList().FirstOrDefault(child => !child.Is(W, "pPr"));
            var ends = new List<OfficeXmlNode>();
            foreach (OfficeXmlNode child in sourceParagraph.Children().ToList()) {
                OfficeXmlNode marker = child.Is(W, "commentRangeStart") || child.Is(W, "commentRangeEnd") ? child
                    : IsCommentReferenceRun(child) ? child.Child(W, "commentReference") : default;
                if (marker.IsNone) continue;

                OfficeXmlNode copy = ImportWordDiffElement(targetParagraph, marker.Is(W, "commentReference") ? child : marker);
                OfficeXmlNode copiedMarker = copy.Is(W, "r") ? copy.Child(W, "commentReference") : copy;
                if (!CarryCommentMarker(copiedMarker, targetPart)) continue;
                if (copy.Is(W, "commentRangeStart")) targetParagraph.InsertBefore(copy, firstContent);
                else ends.Add(copy);
            }
            foreach (OfficeXmlNode end in ends) targetParagraph.Append(end);
        }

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

            // Cell paragraphs aren't in the paragraph lists. Pair them by text, the n-th cell paragraph of a text in the
            // source with the n-th of that text in the target.
            List<OfficeXmlNode> sourceCells = CellParagraphs(source.Main);
            if (!sourceCells.Any(HasCommentMarkers)) return;
            var targetCells = new Dictionary<string, Queue<OfficeXmlNode>>(StringComparer.Ordinal);
            foreach (OfficeXmlNode paragraph in CellParagraphs(target.Main)) {
                string text = paragraph.InnerText;
                if (!targetCells.TryGetValue(text, out Queue<OfficeXmlNode>? queue)) targetCells[text] = queue = new Queue<OfficeXmlNode>();
                queue.Enqueue(paragraph);
            }
            foreach (OfficeXmlNode paragraph in sourceCells) {
                if (!targetCells.TryGetValue(paragraph.InnerText, out Queue<OfficeXmlNode>? queue) || queue.Count == 0) continue;
                OfficeXmlNode targetParagraph = queue.Dequeue();
                if (HasCommentMarkers(paragraph)) CarryParagraphComments(paragraph, targetParagraph);
            }
        }

        private static bool HasCommentMarkers(OfficeXmlNode paragraph) =>
            paragraph.Children().ToList().Any(child => IsCommentMarker(child) || IsCommentReferenceRun(child));

        private static List<OfficeXmlNode> CellParagraphs(WordPartView? part) =>
            part == null || part.Root.IsNone ? new List<OfficeXmlNode>()
                : part.Root.DescendantElements(excludeUnknownContent: false).Where(element => element.Is(W, "p") && element.Parent.Is(W, "tc")).ToList();

        /// <summary>
        /// Drops what can't stand of the carried comments once every story is written: a carried comment no reference
        /// points at, and a range missing its other end.
        /// </summary>
        private static void FinishCarryingComments(WordPackageView target) {
            if (target.Main?.Root.Tree is not { } tree || !CarriedCommentState.TryGetValue(tree, out CarriedComments? state)) return;
            CarriedCommentState.Remove(tree);
            var roots = new List<OfficeXmlNode> { target.Main.Root };
            foreach (string type in new[] { WordPackageView.FootnotesRelationshipType, WordPackageView.EndnotesRelationshipType }) {
                if (target.Main.FirstPart(type) is { } notes && !notes.Root.IsNone) roots.Add(notes.Root);
            }
            state.RemoveIncomplete(roots);
        }

        private sealed class CarriedComments {
            private readonly Dictionary<string, OfficeXmlNode> _sourceComments = new(StringComparer.Ordinal);
            // How many comments of each author and text the target has; each one stands for one source comment.
            private readonly Dictionary<string, int> _targetSignatures = new(StringComparer.Ordinal);
            private readonly Func<OfficeXmlNode> _targetRoot;
            private readonly WordPartView? _sourcePart;
            private readonly Dictionary<string, string?> _ids = new(StringComparer.Ordinal);
            private readonly Dictionary<string, OfficeXmlNode> _copies = new(StringComparer.Ordinal);
            private readonly HashSet<string> _placed = new(StringComparer.Ordinal);
            private int _nextId;

            internal CarriedComments(OfficeXmlNode sourceComments, OfficeXmlNode targetComments, Func<OfficeXmlNode> targetRoot, WordPartView? sourcePart) {
                _targetRoot = targetRoot;
                _sourcePart = sourcePart;
                foreach (OfficeXmlNode comment in sourceComments.Children(W, "comment")) {
                    if (comment.Attribute(W, "id") is { } id && !_sourceComments.ContainsKey(id)) _sourceComments.Add(id, comment);
                }
                if (targetComments.IsNone) return;
                foreach (OfficeXmlNode comment in targetComments.Children(W, "comment")) {
                    string signature = Signature(comment);
                    _targetSignatures[signature] = _targetSignatures.TryGetValue(signature, out int count) ? count + 1 : 1;
                    if (int.TryParse(comment.Attribute(W, "id"), System.Globalization.NumberStyles.Integer,
                            System.Globalization.CultureInfo.InvariantCulture, out int id) && id >= _nextId) {
                        _nextId = id + 1;
                    }
                }
            }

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
                        _copies.Add(id, copy);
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
                    if (!referenced) copy.Value.Remove();
                    foreach (OfficeXmlNode marker in found) {
                        if (marker.Is(W, "commentReference")) {
                            if (!referenced) RemoveReference(marker);
                        } else {
                            marker.Remove();
                        }
                    }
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
