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
            List<(int Number, WordComment Comment)> comments,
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
            WordComment root = ResolveCommentThreadRoot(comment, commentsById);
            if (!commentMap.TryGetValue(commentId!, out int number)) {
                if (comments.Any(entry => ReferenceEquals(entry.Comment, root))) {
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

        private static WordComment ResolveCommentThreadRoot(WordComment comment, Dictionary<string, WordComment> commentsById) {
            var visited = new HashSet<WordComment>();
            WordComment current = comment;
            while (visited.Add(current) && !string.IsNullOrEmpty(current.ParentParaId)) {
                string parentParaId = current.ParentParaId!;
                WordComment? parent = commentsById.Values.FirstOrDefault(candidate =>
                    string.Equals(candidate.ParaId, parentParaId, StringComparison.Ordinal));
                if (parent == null || visited.Contains(parent)) break;
                current = parent;
            }

            return current;
        }

        private static void AppendComments(
            IDocument htmlDoc,
            IElement body,
            List<(int Number, WordComment Comment)> comments,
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
                AppendCommentListItem(htmlDoc, ol, $"comment{number.ToString(CultureInfo.InvariantCulture)}", comment, cancellationToken);
            }
            commentSection.AppendChild(ol);
            body.AppendChild(commentSection);
        }

        private static void AppendCommentListItem(IDocument htmlDoc, IElement parent, string id, WordComment comment, CancellationToken cancellationToken) {
            var li = CreateOutputElement(htmlDoc, "li");
            SetOutputAttribute(li, "id", id, "Comment:id");
            SetIfNotEmpty(li, "data-word-comment-id", comment.Id);
            SetIfNotEmpty(li, "data-author", comment.Author);
            SetIfNotEmpty(li, "data-initials", comment.Initials);
            if (comment.DateTime.HasValue) {
                SetOutputAttribute(li, "data-date", comment.DateTime.Value.ToString("o", CultureInfo.InvariantCulture), "Comment:data-date");
            }

            var paragraph = CreateOutputElement(htmlDoc, "p");
            SetOutputText(htmlDoc, paragraph, comment.Text ?? string.Empty, "Comment:text");
            li.AppendChild(paragraph);

            var replies = comment.Replies;
            if (replies.Count > 0) {
                var replyList = CreateOutputElement(htmlDoc, "ol");
                SetOutputAttribute(replyList, "class", "comment-replies", "CommentReplies:class");
                for (int i = 0; i < replies.Count; i++) {
                    cancellationToken.ThrowIfCancellationRequested();
                    AppendCommentListItem(htmlDoc, replyList, $"{id}-reply{(i + 1).ToString(CultureInfo.InvariantCulture)}", replies[i], cancellationToken);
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
