using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    // A wrapper for Word document comments.
    [PowerForge.Fluent.Fluent, PowerForge.Fluent.FluentScope]
    public partial class WordComment {

        internal static WordComment Create(WordDocument document, string author, string initials, string comment, WordComment? parent = null) {
            OfficeXmlNode paragraph = OfficeXmlNode.None.CreateElement(W, "p");
            AddWordChild(AddWordChild(paragraph, "r"), "t").SetInnerText(comment);
            return Create(document, author, initials, new[] { paragraph }, parent);
        }

        internal static WordComment Create(WordDocument document, string author, string initials, Action<WordParagraph> content) {
            WordComment comment = Create(document, author, initials, new[] { OfficeXmlNode.None.CreateElement(W, "p") });
            try {
                content(WordParagraph.Wrap(document, comment.CommentNode.WChild("p")));
            } catch {
                comment.Remove();
                throw;
            }
            return comment;
        }

        internal static WordComment Create(WordDocument document, string author, string initials,
            IReadOnlyList<OfficeXmlNode> paragraphs, WordComment? parent = null) {
            ArgumentNullException.ThrowIfNull(document);
            ArgumentNullException.ThrowIfNull(paragraphs);

            OfficeXmlNode comments = GetCommentRoot(document, extended: false, create: true);
            OfficeXmlNode extensions = GetCommentRoot(document, extended: true, create: true);
            WordCommentIdentityState identities = WordCommentIdentityState.Get(document, comments, extensions);
            string paragraphId = identities.NextParagraphId();
            string id = identities.NextId();

            OfficeXmlNode comment = AddWordChild(comments, "comment");
            comment.SetAttribute(W, "initials", initials);
            comment.SetAttribute(W, "author", author);
            comment.SetAttribute(W, "date", OfficeIMO.Core.Internal.OfficeTimestamp.Format(DateTimeOffset.UtcNow));
            comment.SetAttribute(W, "id", id);
            if (paragraphs.Count == 0) {
                OfficeXmlNode empty = AddWordChild(comment, "p");
                SetParagraphId(empty, paragraphId);
                AddWordChild(AddWordChild(empty, "r"), "t");
            } else {
                for (int index = 0; index < paragraphs.Count; index++) {
                    OfficeXmlNode paragraph = WordParagraph.InsertBeforeTerminalExtension(comment, paragraphs[index].Clone());
                    if (index == 0) SetParagraphId(paragraph, paragraphId);
                }
            }

            string? parentId = parent == null ? null : EnsureCommentParaId(parent, identities, extensions);
            OfficeXmlNode extension = AppendCommentExtension(extensions);
            SetMetadata(extension, "paraId", paragraphId);
            if (parentId != null) SetMetadata(extension, "paraIdParent", parentId);
            identities.Added(comment);
            document.EnsureCommentAuthor(author);
            if (parent != null) AnchorReplyBesideParent(document, parent, id);
            document._ownedModel?.MarkChanged();
            return new WordComment(document, comment, extension);
        }

        /// <summary>
        /// Word keeps only comments anchored in a story and drops an unanchored reply when the file opens. A reply
        /// shares its parent's range: its range start and end sit right after the parent's, and its reference run
        /// follows the parent's reference so the thread keeps its order.
        /// </summary>
        private static void AnchorReplyBesideParent(WordDocument document, WordComment parent, string replyId) {
            string? parentId = parent.Id;
            if (string.IsNullOrEmpty(parentId)) return;
            foreach (var story in WordFieldInventory.EnumerateStories(document)) {
                OfficeXmlNode start = default, end = default, reference = default;
                foreach (OfficeXmlNode node in FindMarkers(story.Root, parentId!)) {
                    if (node.LocalName == "commentRangeStart" && start.IsNone) start = node;
                    else if (node.LocalName == "commentRangeEnd" && end.IsNone) end = node;
                    else if (node.LocalName == "commentReference" && reference.IsNone) reference = node;
                }
                if (end.IsNone && reference.IsNone) continue;

                if (!start.IsNone) {
                    start.InsertAfterSelf(start.CreateElement(W, "commentRangeStart")).SetAttribute(W, "id", replyId);
                }
                OfficeXmlNode replyEnd = default;
                if (!end.IsNone) {
                    replyEnd = end.InsertAfterSelf(end.CreateElement(W, "commentRangeEnd"));
                    replyEnd.SetAttribute(W, "id", replyId);
                }
                OfficeXmlNode after = reference.IsNone ? replyEnd : reference.Parent.Is(W, "r") ? reference.Parent : reference;
                OfficeXmlNode run = after.CreateElement(W, "r");
                run.Append(run.CreateElement(W, "commentReference")).SetAttribute(W, "id", replyId);
                after.InsertAfterSelf(run);
                return;
            }
        }

        internal static IReadOnlyList<WordComment> GetAllComments(WordDocument document) {
            ArgumentNullException.ThrowIfNull(document);
            OfficeXmlNode comments = GetCommentRoot(document, extended: false, create: false);
            var result = new List<WordComment>();
            if (comments.IsNone) return result;
            OfficeXmlNode[] extensions = ReadExtensions(document);
            var indexed = IndexCommentExByParagraphId(extensions);
            int position = 0;
            foreach (OfficeXmlNode node in comments.Children(W, "comment"))
                result.Add(new WordComment(document, node, FindCommentExForComment(node, extensions, indexed, position++)));
            return result;
        }

        private static OfficeXmlNode[] ReadExtensions(WordDocument document) =>
            GetCommentRoot(document, extended: true, create: false).Elements(WordXml.W15, "commentEx").ToArray();

        /// <summary>
        /// Deletes this comment and removes all references from the document.
        /// </summary>
        public void Remove() {
            if (_removed) return;
            OfficeXmlNode comment = CommentNode;
            if (comment.Parent.IsNone) {
                _removed = true;
                return;
            }
            OfficeXmlNode extension = FindCommentEx();
            if (!extension.IsNone) extension.Remove();
            comment.Remove();
            _removed = true;

            RemoveReferencesFromAllContentParts();
            _document._ownedModel?.MarkChanged();
        }

        /// <summary>
        /// Creates a reply to this comment.
        /// </summary>
        /// <param name="text">Reply text.</param>
        /// <param name="author">Author of the reply.</param>
        /// <param name="initials">Initials of the author.</param>
        /// <returns>Newly created reply comment.</returns>
        public WordComment AddReply(string text, string author, string initials) {
            return Create(_document, author, initials, text, this);
        }

        /// <summary>
        /// Marks this comment as resolved in the modern comment metadata part.
        /// </summary>
        public WordComment MarkResolved() {
            return SetResolved(true);
        }

        /// <summary>
        /// Marks this comment as unresolved in the modern comment metadata part.
        /// </summary>
        public WordComment MarkUnresolved() {
            return SetResolved(false);
        }

        /// <summary>
        /// Sets the resolved state for this comment in the modern comment metadata part.
        /// </summary>
        /// <param name="resolved">Whether the comment should be marked resolved.</param>
        [PowerForge.Fluent.FluentMutator]
        internal WordComment SetResolved(bool resolved) {
            SetMetadata(EnsureCommentEx(), "done", resolved ? "true" : "false");
            _document._ownedModel?.MarkChanged();
            return this;
        }

        /// <summary>
        /// Deletes this comment and all replies in its thread.
        /// </summary>
        public void DeleteThread() {
            var replies = _document.Comments.Where(comment => comment.ParentParaId != null)
                .ToLookup(comment => comment.ParentParaId!, StringComparer.Ordinal);
            var pending = new Stack<WordComment>();
            var seen = new HashSet<OfficeXmlNode>();
            var thread = new List<WordComment>();
            pending.Push(this);
            while (pending.Count > 0) {
                WordComment comment = pending.Pop();
                if (!seen.Add(comment.CommentNode)) continue;
                thread.Add(comment);
                if (comment.ParaId is { } id)
                    foreach (WordComment reply in replies[id]) pending.Push(reply);
            }
            for (int index = thread.Count - 1; index >= 0; index--) thread[index].Remove();
        }

        private void RemoveReferencesFromAllContentParts() {
            string? id = Id;
            if (string.IsNullOrEmpty(id)) return;
            foreach (var story in WordFieldInventory.EnumerateStories(_document)) {
                foreach (OfficeXmlNode marker in FindMarkers(story.Root, id!)) {
                    OfficeXmlNode parent = marker.Parent;
                    marker.Remove();
                    if (marker.Is(W, "commentReference") && parent.Is(W, "r") &&
                        !parent.Elements().Any(child => !child.Is(W, "rPr"))) parent.Remove();
                }
            }
        }

        /// <summary>The comment's markers in the content Word reads. The order counts only when a marker is repeated.</summary>
        private static List<OfficeXmlNode> FindMarkers(OfficeXmlNode story, string id) {
            if (story.Tree is not { } tree) return new List<OfficeXmlNode>();
            List<OfficeXmlNode> markers = WordElementIndex.MarkersOfComment(tree, id);
            bool plain = markers.Count < 2 || markers.Select(marker => marker.LocalName).Distinct().Count() == markers.Count;
            foreach (OfficeXmlNode marker in markers) {
                for (OfficeXmlNode parent = marker.Parent; plain && parent.Exists; parent = parent.Parent) plain = parent.NamespaceId == W;
            }
            // Markup outside the main vocabulary, such as a compatibility branch, decides which markers count.
            return plain ? markers : WordFieldInventory.EnumerateFieldContent(story).Where(markers.Contains).ToList();
        }

        private int PositionInComments(OfficeXmlNode comments) {
            OfficeXmlNode current = CommentNode;
            int position = 0;
            foreach (OfficeXmlNode comment in comments.Children(W, "comment")) {
                if (comment == current) return position;
                position++;
            }
            return -1;
        }

        private OfficeXmlNode FindCommentEx() {
            if (_commentEx.Exists && GetCommentParagraphId(CommentNode) is { } known && _commentEx.Attr(WordXml.W15, "paraId") == known &&
                _commentEx.Parent == GetCommentRoot(_document, extended: true, create: false)) return _commentEx;
            int position = PositionInComments(GetCommentRoot(_document, extended: false, create: false));
            if (position < 0) return _commentEx;
            OfficeXmlNode[] extensions = ReadExtensions(_document);
            _commentEx = FindCommentExForComment(CommentNode, extensions, IndexCommentExByParagraphId(extensions), position);
            return _commentEx;
        }

        private OfficeXmlNode EnsureCommentEx() {
            OfficeXmlNode comments = GetCommentRoot(_document, extended: false, create: false);
            if (comments.IsNone) throw new InvalidOperationException("Comments part is missing.");
            if (CommentNode.Parent != comments) throw new InvalidOperationException("Comment is no longer present in the document.");

            OfficeXmlNode extensions = GetCommentRoot(_document, extended: true, create: true);
            WordCommentIdentityState identities = WordCommentIdentityState.Get(_document, comments, extensions);

            OfficeXmlNode extension = FindCommentEx();
            if (!extension.IsNone) return extension;

            string? id = GetCommentParagraphId(CommentNode);
            if (id == null) throw new InvalidOperationException("The comment has no stable paragraph identity.");
            extension = AppendCommentExtension(extensions);
            SetMetadata(extension, "paraId", id);
            _commentEx = extension;
            identities.Added(CommentNode);
            return extension;
        }
    }
}
