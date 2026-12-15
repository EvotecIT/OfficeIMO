using AngleSharp.Dom;
using OfficeIMO.OpenXml.Internal;
using System.Globalization;

namespace OfficeIMO.Word.Html {
    internal partial class HtmlToWordConverter {
        private sealed class HtmlCommentInfo {
            public string Text { get; init; } = string.Empty;
            public string Author { get; init; } = string.Empty;
            public string Initials { get; init; } = string.Empty;
            public DateTime? Date { get; init; }
            public List<HtmlCommentInfo> Replies { get; } = new();
        }

        private void CaptureCommentSections(IDocument document, CancellationToken cancellationToken = default) {
            var commentSection = document.QuerySelector("section.comments");
            if (commentSection == null) {
                return;
            }

            var rootList = commentSection.Children.FirstOrDefault(element => string.Equals(element.TagName, "OL", StringComparison.OrdinalIgnoreCase));
            if (rootList != null) {
                foreach (var item in rootList.Children.Where(element => string.Equals(element.TagName, "LI", StringComparison.OrdinalIgnoreCase))) {
                    cancellationToken.ThrowIfCancellationRequested();
                    var id = item.GetAttribute("id");
                    if (!string.IsNullOrEmpty(id)) {
                        _commentMap[id!] = CaptureCommentListItem(item, cancellationToken);
                    }
                }
            }

            commentSection.Remove();
        }

        private static HtmlCommentInfo CaptureCommentListItem(IElement item, CancellationToken cancellationToken) {
            var textParagraph = item.Children.FirstOrDefault(element => string.Equals(element.TagName, "P", StringComparison.OrdinalIgnoreCase));
            var comment = new HtmlCommentInfo {
                Text = textParagraph?.TextContent?.Trim() ?? item.TextContent?.Trim() ?? string.Empty,
                Author = item.GetAttribute("data-author") ?? string.Empty,
                Initials = item.GetAttribute("data-initials") ?? string.Empty,
                Date = TryParseCommentDate(item.GetAttribute("data-date"))
            };

            var repliesList = item.Children.FirstOrDefault(element =>
                string.Equals(element.TagName, "OL", StringComparison.OrdinalIgnoreCase) &&
                string.Equals(element.GetAttribute("class"), "comment-replies", StringComparison.OrdinalIgnoreCase));
            if (repliesList != null) {
                foreach (var reply in repliesList.Children.Where(element => string.Equals(element.TagName, "LI", StringComparison.OrdinalIgnoreCase))) {
                    cancellationToken.ThrowIfCancellationRequested();
                    comment.Replies.Add(CaptureCommentListItem(reply, cancellationToken));
                }
            }

            return comment;
        }

        private static DateTime? TryParseCommentDate(string? value) {
            if (string.IsNullOrWhiteSpace(value)) {
                return null;
            }

            if (DateTime.TryParse(value, CultureInfo.InvariantCulture, DateTimeStyles.RoundtripKind, out var date)) {
                return date;
            }

            return null;
        }

        /// <summary>
        /// Remembers the first run of an exported comment range, so the comment added at its reference starts there.
        /// A range split over several paragraphs starts at its first piece.
        /// </summary>
        private void RecordCommentRangeStart(string[] ids, WordParagraph paragraph, (int Count, bool HadReusableRun) runStart) {
            List<WordParagraph> runs = paragraph.GetRuns().ToList();
            int first = FirstEmittedTextRunIndex(runStart, runs);
            if (first >= runs.Count) return;
            OfficeXmlNode run = runs[first].RunNode();
            if (run.IsNone) return;
            foreach (string id in ids) _commentRangeStarts[id] = run;
        }

        /// <summary>The comments a mark covers whose range start is not recorded yet.</summary>
        private string[] PendingCommentRangeIds(IElement mark) =>
            (mark.GetAttribute("data-word-comment-id") ?? string.Empty)
                .Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries)
                .Where(id => !_commentRangeStarts.ContainsKey(id))
                .ToArray();

        /// <summary>Moves the range start of a comment added to <paramref name="paragraph"/> to the recorded first run of its range.</summary>
        private void ApplyCommentRangeStart(string? exportedId, WordParagraph paragraph, WordComment comment) {
            if (string.IsNullOrEmpty(exportedId) || !_commentRangeStarts.TryGetValue(exportedId!, out OfficeXmlNode run)) return;
            _commentRangeStarts.Remove(exportedId!);
            if (run.Parent.IsNone) return;
            OfficeXmlNode start = paragraph.Node().Elements(WordXml.W, "commentRangeStart")
                .FirstOrDefault(marker => marker.WAttr("id") == comment.Id);
            if (start.IsNone) return;
            start.Remove();
            run.Parent.InsertBefore(start, run);
        }

        private bool TryProcessCommentAnchor(
            string anchor,
            string? exportedId,
            WordSection section,
            ref WordParagraph? currentParagraph,
            WordTableCell? cell,
            WordHeaderFooter? headerFooter) {
            if (!_commentMap.TryGetValue(anchor, out var comment)) {
                return false;
            }

            currentParagraph ??= AddParagraphInScope(section, cell, headerFooter);
            if (!currentParagraph.GetRuns().Any()) {
                currentParagraph.AddText(string.Empty);
            }

            var created = currentParagraph.AddComment(comment.Author, comment.Initials, comment.Text);
            ApplyCommentRangeStart(exportedId, currentParagraph, created);
            if (created != null) {
                if (comment.Date.HasValue) {
                    created.DateTime = comment.Date.Value;
                }

                foreach (var reply in comment.Replies) {
                    var createdReply = created.AddReply(reply.Author, reply.Initials, reply.Text);
                    if (reply.Date.HasValue) {
                        createdReply.DateTime = reply.Date.Value;
                    }
                }
            }

            return true;
        }

        private void ProcessRawHtmlComment(
            IComment comment,
            WordSection section,
            ref WordParagraph? currentParagraph,
            WordTableCell? cell,
            WordHeaderFooter? headerFooter,
            HtmlWordExportOptions options) {
            if (!options.ImportHtmlComments) {
                AddDiagnostic(options, "html-comment-skipped", "HTML comment was skipped because raw HTML comment import is disabled.", "comment");
                return;
            }

            var text = comment.TextContent?.Trim();
            if (string.IsNullOrWhiteSpace(text)) {
                AddDiagnostic(options, "html-comment-skipped", "HTML comment was skipped because it was empty.", "comment");
                return;
            }

            currentParagraph ??= AddParagraphInScope(section, cell, headerFooter);
            if (!currentParagraph.GetRuns().Any()) {
                currentParagraph.AddText(string.Empty);
            }

            currentParagraph.AddComment(options.HtmlCommentAuthor, options.HtmlCommentInitials, text!);
            HideLastCommentReference(currentParagraph);
        }

        private static void HideLastCommentReference(WordParagraph paragraph) {
            OfficeXmlNode referenceRun = paragraph.Node()
                .WElements("r")
                .LastOrDefault(run => run.WChild("commentReference").Exists);
            if (referenceRun.IsNone) {
                return;
            }

            OfficeXmlNode properties = referenceRun.GetOrAddChild(WordXml.W, "rPr", WRView.Order);
            WordXmlEdits.ReplaceChild(properties, "vanish", WRPrView.Order);
        }
    }
}
