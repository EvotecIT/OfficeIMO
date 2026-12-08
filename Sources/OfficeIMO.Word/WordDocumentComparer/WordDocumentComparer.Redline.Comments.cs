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
            CarriedCommentState.Add(tree, new CarriedComments(sourceComments, targetComments, () => WordComment.GetCommentRoot(document, extended: false, create: true)));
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
        /// Carries the comments of source paragraphs that were left as they are, onto the target paragraph each was matched
        /// with, then drops what can't stand: a carried comment no reference points at, and a range missing its other end.
        /// </summary>
        private static void FinishCarryingComments(
            WordPartView? targetMain,
            IReadOnlyList<RedlineParagraphEntry> sourceParagraphs,
            IReadOnlyList<RedlineParagraphEntry> targetParagraphs,
            Func<RedlineParagraphEntry, RedlineParagraphEntry?> matchedTarget) {
            if (targetMain?.Root.Tree is not { } tree || !CarriedCommentState.TryGetValue(tree, out CarriedComments? state)) return;

            foreach (RedlineParagraphEntry source in sourceParagraphs) {
                if (!source.Paragraph.Children().ToList().Any(child => IsCommentMarker(child) || IsCommentReferenceRun(child))) continue;
                if (matchedTarget(source) is { } target) CarryParagraphComments(source.Paragraph, target.Paragraph);
            }

            CarriedCommentState.Remove(tree);
            state.RemoveIncomplete(targetMain);
        }

        private sealed class CarriedComments {
            private readonly Dictionary<string, OfficeXmlNode> _sourceComments = new(StringComparer.Ordinal);
            // How many comments of each author and text the target has; each one stands for one source comment.
            private readonly Dictionary<string, int> _targetSignatures = new(StringComparer.Ordinal);
            private readonly Func<OfficeXmlNode> _targetRoot;
            private readonly Dictionary<string, string?> _ids = new(StringComparer.Ordinal);
            private readonly Dictionary<string, OfficeXmlNode> _copies = new(StringComparer.Ordinal);
            private readonly HashSet<string> _placed = new(StringComparer.Ordinal);
            private int _nextId;

            internal CarriedComments(OfficeXmlNode sourceComments, OfficeXmlNode targetComments, Func<OfficeXmlNode> targetRoot) {
                _targetRoot = targetRoot;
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
                        // Paragraph ids are unique in a document, and relationship ids name the source's parts.
                        foreach (OfficeXmlNode element in copy.DescendantElements(excludeUnknownContent: false).Prepend(copy).ToList()) {
                            foreach (OfficeXmlAttribute attribute in element.Attributes().ToList()) {
                                if (attribute.NamespaceUri == WordXml.W14 && attribute.LocalName is "paraId" or "textId") {
                                    element.RemoveAttribute(copy.Tree!.Namespaces.GetId(WordXml.W14, out _), attribute.LocalName);
                                } else if (attribute.NamespaceUri == OfficeRelationshipNamespace) {
                                    element.RemoveAttribute(OfficeXmlNamespaces.Relationships, attribute.LocalName);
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

            internal void RemoveIncomplete(WordPartView targetMain) {
                foreach (KeyValuePair<string, OfficeXmlNode> copy in _copies) {
                    string id = copy.Key;
                    bool referenced = _placed.Contains("commentReference\u001f" + id);
                    bool ranged = _placed.Contains("commentRangeStart\u001f" + id) && _placed.Contains("commentRangeEnd\u001f" + id);
                    if (referenced && ranged) continue;
                    if (!referenced) copy.Value.Remove();
                    foreach (OfficeXmlNode marker in targetMain.Root.DescendantElements(excludeUnknownContent: false).ToList()) {
                        if (!IsCommentMarker(marker) || marker.Attribute(W, "id") != id) continue;
                        if (marker.Is(W, "commentReference")) {
                            if (!referenced) RemoveReference(marker);
                        } else if (!referenced || !ranged) {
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
