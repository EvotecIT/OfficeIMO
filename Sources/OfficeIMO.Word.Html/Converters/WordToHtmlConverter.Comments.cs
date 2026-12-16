using AngleSharp.Dom;
using System.Globalization;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Word.Html {
    internal partial class WordToHtmlConverter {
        private static bool TryAppendCommentReference(
            IDocument htmlDoc,
            WordParagraph run,
            WordHtmlExportOptions options,
            Dictionary<string, WordComment> commentsById,
            Dictionary<string, WordComment> commentsByParaId,
            List<(int Number, WordComment Comment)> comments,
            HashSet<WordComment> listedCommentRoots,
            Dictionary<string, int> commentMap,
            List<INode> nodes,
            OfficeXmlNode occurrence = default) {
            OfficeXmlNode runNode = run.RunNode();
            if (!options.IncludeComments || runNode.IsNone) {
                return false;
            }

            OfficeXmlNode commentReference = occurrence.Exists
                ? occurrence
                : runNode.Elements(WordXml.W, "commentReference").FirstOrDefault(WordConverterNodes.IsModelElement);
            var commentId = commentReference.WAttr("id");
            if (string.IsNullOrEmpty(commentId)) {
                return false;
            }

            if (!commentsById.TryGetValue(commentId!, out var comment)) {
                return true;
            }

            // Word anchors a reply beside its parent; the thread is listed once, under its root comment. The first
            // thread member whose reference is met anchors the thread, whether it is the root (the usual case) or a
            // reply (when the root's reference was removed or comes later). Further references to that member
            // repeat the anchor; references to the thread's other members are skipped.
            WordComment root = ResolveCommentThreadRoot(comment, commentsByParaId);
            if (!commentMap.TryGetValue(commentId!, out int number)) {
                if (!listedCommentRoots.Add(root)) {
                    return true;
                }

                number = comments.Count + 1;
                commentMap[commentId!] = number;
                comments.Add((number, root));
            }

            comment = root;
            commentId = root.Id ?? commentId;

            var sup = CreateOutputElement(htmlDoc, "sup");
            var anchor = CreateOutputElement(htmlDoc, "a");
            string numberText = number.ToString(CultureInfo.InvariantCulture);
            SetOutputAttribute(htmlDoc, anchor, "href", $"#comment{numberText}", "CommentReference:href");
            SetOutputAttribute(htmlDoc, anchor, "id", $"commentref{numberText}", "CommentReference:id");
            SetOutputAttribute(htmlDoc, anchor, "data-word-comment-id", commentId!, "CommentReference:comment-id");
            if (!string.IsNullOrEmpty(comment.Author)) {
                SetOutputAttribute(htmlDoc, anchor, "title", $"Comment by {comment.Author}", "CommentReference:title");
            }
            SetOutputText(htmlDoc, anchor, $"[{numberText}]", "CommentReference:text");
            sup.AppendChild(anchor);
            nodes.Add(sup);
            return true;
        }

        /// <summary>The comments by paragraph identifier, the first one winning, so a reply finds its parent by lookup.</summary>
        private static Dictionary<string, WordComment> IndexCommentsByParaId(IEnumerable<WordComment> comments) {
            var index = new Dictionary<string, WordComment>(StringComparer.Ordinal);
            foreach (WordComment comment in comments) {
                if (!string.IsNullOrEmpty(comment.ParaId) && !index.ContainsKey(comment.ParaId!)) index.Add(comment.ParaId!, comment);
            }
            return index;
        }

        /// <summary>
        /// The replies to each comment by the parent's paragraph identifier, in document order, read once so the comment list
        /// does not reload every comment for each one it writes.
        /// </summary>
        private static Dictionary<string, List<WordComment>> IndexCommentRepliesByParent(IReadOnlyList<WordComment> comments) {
            var replies = new Dictionary<string, List<WordComment>>(StringComparer.Ordinal);
            foreach (WordComment comment in comments) {
                string? parentParaId = comment.ParentParaId;
                if (string.IsNullOrEmpty(parentParaId)) continue;
                if (!replies.TryGetValue(parentParaId!, out List<WordComment>? siblings)) {
                    siblings = new List<WordComment>();
                    replies.Add(parentParaId!, siblings);
                }
                siblings.Add(comment);
            }
            return replies;
        }

        /// <summary>
        /// The body runs each comment covers, from its <c>w:commentRangeStart</c> to its <c>w:commentRangeEnd</c> in
        /// document order. A reply's range counts as its thread's, so a run is marked once per thread.
        /// </summary>
        private static Dictionary<OfficeXmlNode, string[]> IndexCommentRanges(
            WordDocument document,
            Dictionary<string, WordComment> commentsById,
            Dictionary<string, WordComment> commentsByParaId) {
            var covered = new Dictionary<OfficeXmlNode, string[]>();
            OfficeXmlNode body = document.BodyNode();
            if (body.IsNone) return covered;
            var open = new List<string>();
            // A thread stays open while any of its ranges (the root's or a reply's) is still open.
            var openMembers = new Dictionary<string, HashSet<string>>(StringComparer.Ordinal);
            foreach (OfficeXmlNode element in body.DescendantElements()) {
                if (element.NamespaceId != WordXml.W || !element.IsModelElement()) continue;
                switch (element.LocalName) {
                    case "commentRangeStart":
                        if (element.WAttr("id") is { Length: > 0 } startId && commentsById.TryGetValue(startId, out WordComment? comment) &&
                            ResolveCommentThreadRoot(comment, commentsByParaId).Id is { Length: > 0 } rootId) {
                            if (!openMembers.TryGetValue(rootId, out HashSet<string>? members)) {
                                members = new HashSet<string>(StringComparer.Ordinal);
                                openMembers[rootId] = members;
                            }
                            members.Add(startId);
                            if (!open.Contains(rootId)) open.Add(rootId);
                        }
                        break;
                    case "commentRangeEnd":
                        if (element.WAttr("id") is { Length: > 0 } endId && commentsById.TryGetValue(endId, out WordComment? ended)) {
                            string endedRoot = ResolveCommentThreadRoot(ended, commentsByParaId).Id ?? endId;
                            if (openMembers.TryGetValue(endedRoot, out HashSet<string>? members)) {
                                members.Remove(endId);
                                if (members.Count > 0) break;
                                openMembers.Remove(endedRoot);
                            }
                            open.Remove(endedRoot);
                        }
                        break;
                    case "r":
                        if (open.Count > 0) covered[element] = open.ToArray();
                        break;
                }
            }
            return covered;
        }

        /// <summary>Highlights a commented run, naming the comments that cover it.</summary>
        private static INode CreateCommentRangeMark(IDocument htmlDoc, INode node, string[] commentIds) {
            IElement mark = CreateOutputElement(htmlDoc, "mark");
            SetOutputAttribute(htmlDoc, mark, "class", HtmlWordRoundTripMarkers.CommentRangeClass, "CommentRange:class");
            SetOutputAttribute(htmlDoc, mark, "data-word-comment-id", string.Join(" ", commentIds), "CommentRange:comment-id");
            mark.AppendChild(node);
            return mark;
        }

        private static WordComment ResolveCommentThreadRoot(WordComment comment, Dictionary<string, WordComment> commentsByParaId) {
            var visited = new HashSet<WordComment>();
            WordComment current = comment;
            while (visited.Add(current) && !string.IsNullOrEmpty(current.ParentParaId)) {
                string parentParaId = current.ParentParaId!;
                if (!commentsByParaId.TryGetValue(parentParaId, out WordComment? parent) || visited.Contains(parent)) break;
                current = parent;
            }

            return current;
        }

        private static void AppendComments(
            IDocument htmlDoc,
            IElement body,
            List<(int Number, WordComment Comment)> comments,
            Dictionary<string, List<WordComment>> repliesByParent,
            WordHtmlExportOptions options,
            CancellationToken cancellationToken) {
            if (!options.IncludeComments || comments.Count == 0) {
                return;
            }

            var commentSection = CreateOutputElement(htmlDoc, "section");
            SetOutputAttribute(commentSection, "class", "comments", "Comments:class");
            var hr = CreateOutputElement(htmlDoc, "hr");
            commentSection.AppendChild(hr);
            var ol = CreateOutputElement(htmlDoc, "ol");
            foreach (var (number, comment) in comments) {
                cancellationToken.ThrowIfCancellationRequested();
                AppendCommentListItem(htmlDoc, ol, $"comment{number.ToString(CultureInfo.InvariantCulture)}", comment, repliesByParent, options, cancellationToken);
            }
            commentSection.AppendChild(ol);
            body.AppendChild(commentSection);
        }

        private static void AppendCommentListItem(
            IDocument htmlDoc,
            IElement parent,
            string id,
            WordComment comment,
            Dictionary<string, List<WordComment>> repliesByParent,
            WordHtmlExportOptions options,
            CancellationToken cancellationToken) {
            var li = CreateOutputElement(htmlDoc, "li");
            SetOutputAttribute(li, "id", id, "Comment:id");
            SetIfNotEmpty(li, "data-word-comment-id", comment.Id);
            SetIfNotEmpty(li, "data-author", comment.Author);
            SetIfNotEmpty(li, "data-initials", comment.Initials);
            if (comment.DateTime.HasValue) {
                SetOutputAttribute(li, "data-date", comment.DateTime.Value.ToString("o", CultureInfo.InvariantCulture), "Comment:data-date");
            }

            var paragraph = CreateOutputElement(htmlDoc, "p");
            // The comment exposes both paragraph and inline views. Enumerate each paragraph
            // once so field results and text controls are filtered run by run.
            var runs = ExpandedStoryRuns(comment.Paragraphs);
            SetOutputText(htmlDoc, paragraph, VisibleText(htmlDoc, runs, options), "Comment:text");
            li.AppendChild(paragraph);

            string? paraId = comment.ParaId;
            if (!string.IsNullOrEmpty(paraId) && repliesByParent.TryGetValue(paraId!, out List<WordComment>? replies)) {
                var replyList = CreateOutputElement(htmlDoc, "ol");
                SetOutputAttribute(replyList, "class", "comment-replies", "CommentReplies:class");
                for (int i = 0; i < replies.Count; i++) {
                    cancellationToken.ThrowIfCancellationRequested();
                    AppendCommentListItem(htmlDoc, replyList, $"{id}-reply{(i + 1).ToString(CultureInfo.InvariantCulture)}", replies[i], repliesByParent, options, cancellationToken);
                }
                li.AppendChild(replyList);
            }

            parent.AppendChild(li);
        }

        private static void SetIfNotEmpty(IElement element, string name, string? value) {
            if (!string.IsNullOrEmpty(value)) {
                SetOutputAttribute(element, name, value!, "CommentMetadata:" + name);
            }
        }
    }
}
