using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using System.Xml;
using static OfficeIMO.Word.OpenXml.WordXml;

namespace OfficeIMO.Word {
    public partial class WordDocument {
        private const string WordprocessingNamespace = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        private const int ReviewBodyOrderBase = 0;
        private const int ReviewHeaderOrderBase = 1_000_000;
        private const int ReviewFooterOrderBase = 2_000_000;
        private const int ReviewFootnoteOrderBase = 3_000_000;
        private const int ReviewEndnoteOrderBase = 4_000_000;
        private const int ReviewRelatedPartOrderStride = 100_000;

        /// <summary>
        /// Inspects comments, comment threads, tracked revisions and unsupported review metadata without mutating the document.
        /// </summary>
        /// <param name="actions">Optional accept/reject operation reports to include in the report.</param>
        public WordReviewReport InspectReview(params WordRevisionOperationReport[] actions) => InspectReview(CancellationToken.None, actions);

        /// <summary>Inspects native review markup with cancellation between source elements, without accepting or rejecting revisions.</summary>
        /// <param name="cancellationToken">Token checked between source elements.</param>
        /// <param name="actions">Optional accept/reject operation reports to include in the report.</param>
        public WordReviewReport InspectReview(CancellationToken cancellationToken, params WordRevisionOperationReport[] actions) {
            cancellationToken.ThrowIfCancellationRequested();
            WordPartView mainPart = WordPackageView.For(this).Main
                ?? throw new InvalidOperationException("MainDocumentPart is missing.");

            ReviewRoot[] roots = GetReviewRoots(mainPart);

            Dictionary<string, CommentTargetInfo> commentTargets = CollectCommentTargets(roots, cancellationToken);
            IReadOnlyList<WordCommentInfo> comments = InspectComments(mainPart, commentTargets, cancellationToken);
            IReadOnlyList<WordRevisionInfo> revisions = InspectRevisions(roots, cancellationToken);
            IReadOnlyList<string> unsupportedMetadata = InspectUnsupportedReviewMetadata(mainPart);

            return new WordReviewReport(comments, revisions, unsupportedMetadata, actions ?? Array.Empty<WordRevisionOperationReport>());
        }

        private static IReadOnlyList<WordCommentInfo> InspectComments(WordPartView mainPart, Dictionary<string, CommentTargetInfo> commentTargets, CancellationToken cancellationToken) {
            OfficeXmlNode commentsRoot = mainPart.FirstPart(WordPackageView.CommentsRelationshipType)?.RootNamed(W, "comments") ?? default;
            if (commentsRoot.IsNone) {
                return Array.Empty<WordCommentInfo>();
            }

            List<OfficeXmlNode> commentElements = commentsRoot.ModelChildren("comment").ToList();
            OfficeXmlNode extended = mainPart.FirstPart(WordPackageView.CommentsExtendedRelationshipType)?.Root ?? default;
            IReadOnlyList<OfficeXmlNode> commentExElements = extended.Is(WordXml.W15, "commentsEx")
                ? extended.Elements().Where(child => child.Is(WordXml.W15, "commentEx")).ToArray() : Array.Empty<OfficeXmlNode>();
            var commentExByParagraphId = WordComment.IndexCommentExByParagraphId(commentExElements);
            var comments = new List<WordCommentInfo>();

            for (int i = 0; i < commentElements.Count; i++) {
                cancellationToken.ThrowIfCancellationRequested();
                OfficeXmlNode comment = commentElements[i];
                OfficeXmlNode commentEx = WordComment.FindCommentExForComment(comment, commentExElements,
                    commentExByParagraphId, i);
                string? id = comment.WAttr("id");
                commentTargets.TryGetValue(id ?? string.Empty, out CommentTargetInfo? target);

                comments.Add(new WordCommentInfo(
                    index: i,
                    id: id,
                    author: comment.WAttr("author"),
                    initials: comment.WAttr("initials"),
                    dateTime: comment.WAttr("date") is { } date ? XmlConvert.ToDateTime(date, XmlDateTimeSerializationMode.RoundtripKind) : null,
                    text: ReadReviewText(comment),
                    paraId: commentEx.Attr(WordXml.W15, "paraId"),
                    parentParaId: commentEx.Attr(WordXml.W15, "paraIdParent"),
                    isResolved: WordXml.ParseOnOff(commentEx.Attr(WordXml.W15, "done")),
                    targetText: target?.Text ?? string.Empty,
                    targetLocationKind: target?.LocationKind,
                    targetPartUri: target?.PartUri,
                    isInTable: target?.IsInTable ?? false,
                    isInContentControl: target?.IsInContentControl ?? false,
                    isInTextBox: target?.IsInTextBox ?? false,
                    documentOrder: target?.DocumentOrder ?? GetReviewDocumentOrder(null, i)));
            }

            return comments;
        }

        private static Dictionary<string, CommentTargetInfo> CollectCommentTargets(IEnumerable<ReviewRoot> roots, CancellationToken cancellationToken) {
            var targets = new Dictionary<string, CommentTargetInfo>(StringComparer.Ordinal);

            foreach (ReviewRoot root in roots) {
                int order = root.OrderBase;
                foreach (OfficeXmlNode element in root.Root.DescendantElements(excludeUnknownContent: true)) {
                    cancellationToken.ThrowIfCancellationRequested();
                    if (element.Is(W, "commentRangeStart") && element.IsModelElement()) {
                        AddCommentRangeTarget(targets, root, element, order);
                    } else if (element.Is(W, "commentReference") && element.IsModelElement()) {
                        AddCommentReferenceTarget(targets, root, element, order);
                    }

                    order++;
                }
            }

            return targets;
        }

        private static void AddCommentRangeTarget(Dictionary<string, CommentTargetInfo> targets, ReviewRoot root, OfficeXmlNode start, int documentOrder) {
            string? id = start.WAttr("id");
            string commentId = id ?? string.Empty;
            if (commentId.Length == 0 || targets.ContainsKey(commentId)) {
                return;
            }

            targets[commentId] = new CommentTargetInfo(
                ReadCommentRangeText(start, commentId),
                root.LocationKind,
                root.PartUri,
                IsInTable(start),
                IsInContentControl(start),
                IsInTextBox(start),
                documentOrder);
        }

        private static void AddCommentReferenceTarget(Dictionary<string, CommentTargetInfo> targets, ReviewRoot root, OfficeXmlNode reference, int documentOrder) {
            string? id = reference.WAttr("id");
            string commentId = id ?? string.Empty;
            if (commentId.Length == 0 || targets.ContainsKey(commentId)) {
                return;
            }

            OfficeXmlNode paragraph = reference.Ancestor(W, "p");
            targets[commentId] = new CommentTargetInfo(
                ReadReviewText(paragraph),
                root.LocationKind,
                root.PartUri,
                IsInTable(reference),
                IsInContentControl(reference),
                IsInTextBox(reference),
                documentOrder);
        }

        private static string ReadCommentRangeText(OfficeXmlNode start, string id) {
            var parts = new List<string>();
            OfficeXmlNode previousParagraph = default;
            OfficeXmlNode previousCell = default;

            for (OfficeXmlNode current = NextReviewElement(start); current.Exists; current = NextReviewElement(current)) {
                if (!IsWordStoryMarkup(current) || current.LocalName == "extLst") continue;
                if (current.Is(W, "commentRangeEnd") && current.WAttr("id") == id) break;
                if (current.NamespaceId != W || current.LocalName is not ("t" or "delText") || !current.IsModelElement()) continue;
                OfficeXmlNode paragraph = current.Ancestor(W, "p");
                OfficeXmlNode cell = current.Ancestor(W, "tc");
                if (parts.Count > 0 && (paragraph != previousParagraph || cell != previousCell)) parts.Add(" ");
                previousParagraph = paragraph;
                previousCell = cell;
                parts.Add(current.InnerText);
            }
            return NormalizeText(string.Concat(parts));
        }

        private static OfficeXmlNode NextReviewElement(OfficeXmlNode element) {
            if (IsWordStoryMarkup(element) && element.LocalName != "extLst" && element.FirstChild is { Exists: true } first) return first;
            for (OfficeXmlNode current = element; current.Exists; current = current.Parent) {
                if (current.NextSibling is { Exists: true } next) return next;
            }
            return default;
        }

        private static IReadOnlyList<WordRevisionInfo> InspectRevisions(IEnumerable<ReviewRoot> roots, CancellationToken cancellationToken) {
            var revisions = new List<WordRevisionInfo>();

            foreach (ReviewRoot root in roots) {
                int order = root.OrderBase;
                foreach (OfficeXmlNode element in root.Root.DescendantElements(excludeUnknownContent: true)) {
                    cancellationToken.ThrowIfCancellationRequested();
                    if (!TryGetWordRevision(element, out WordReviewRevisionType revisionType)) {
                        order++;
                        continue;
                    }

                    revisions.Add(new WordRevisionInfo(
                        index: revisions.Count,
                        revisionType: revisionType,
                        elementName: element.LocalName,
                        id: GetWordprocessingAttribute(element, "id"),
                        author: GetWordprocessingAttribute(element, "author"),
                        dateTime: ParseDate(GetWordprocessingAttribute(element, "date")),
                        affectedText: ReadReviewText(element),
                        locationText: GetLocationText(element),
                        locationKind: root.LocationKind,
                        partUri: root.PartUri,
                        isInTable: IsInTable(element),
                        isInContentControl: IsInContentControl(element),
                        isInTextBox: IsInTextBox(element),
                        documentOrder: order));
                    order++;
                }
            }

            return revisions;
        }

        private static IReadOnlyList<string> InspectUnsupportedReviewMetadata(WordPartView mainPart) {
            var details = new List<string>();
            WordPartView? durableIds = mainPart.FirstPart(WordPackageView.CommentsIdsRelationshipType);
            if (durableIds != null)
                details.Add($"{durableIds.PartName}: durable comment ids are preserved but not yet mapped to comment readback.");
            WordPartView? people = mainPart.FirstPart(WordPackageView.PeopleRelationshipType);
            if (people != null)
                details.Add($"{people.PartName}: people metadata is preserved but not yet mapped to authors.");

            var relatedParts = mainPart.Relationships.Select(relationship => mainPart.GetPartById(relationship.Id))
                .OfType<WordPartView>().Where(IsModernReviewMetadataPart);
            foreach (WordPartView part in relatedParts.OrderBy(part => part.PartName, StringComparer.OrdinalIgnoreCase)) {
                string detail = IsCommentsExtensibleMetadataPart(part)
                    ? $"{part.PartName}: extensible comment metadata is preserved but not yet parsed. ({part.ContentType})"
                    : $"{part.PartName} ({part.ContentType})";
                if (!details.Contains(detail, StringComparer.OrdinalIgnoreCase)) details.Add(detail);
            }
            return details;
        }

        private static bool IsModernReviewMetadataPart(WordPartView part) =>
            IsCommentsExtensibleMetadataPart(part) || MatchesPartNameOrType(part, "commentsIds") || MatchesPartNameOrType(part, "people");

        private static bool IsCommentsExtensibleMetadataPart(WordPartView part) => MatchesPartNameOrType(part, "commentsExtensible");

        private static bool MatchesPartNameOrType(WordPartView part, string text) =>
            ContainsIgnoreCase(part.PartName, text) || ContainsIgnoreCase(part.ContentType ?? string.Empty, text);

        private static bool TryGetRevisionType(string localName, out WordReviewRevisionType revisionType) {
            switch (localName) {
                case "ins":
                    revisionType = WordReviewRevisionType.Insertion;
                    return true;
                case "del":
                    revisionType = WordReviewRevisionType.Deletion;
                    return true;
                case "moveFrom":
                    revisionType = WordReviewRevisionType.MoveFrom;
                    return true;
                case "moveTo":
                    revisionType = WordReviewRevisionType.MoveTo;
                    return true;
                case "pPrChange":
                    revisionType = WordReviewRevisionType.ParagraphFormatting;
                    return true;
                case "rPrChange":
                    revisionType = WordReviewRevisionType.RunFormatting;
                    return true;
                case "tblPrChange":
                case "tblGridChange":
                    revisionType = WordReviewRevisionType.TableFormatting;
                    return true;
                case "tblPrExChange":
                case "trPrChange":
                    revisionType = WordReviewRevisionType.TableRowFormatting;
                    return true;
                case "tcPrChange":
                    revisionType = WordReviewRevisionType.TableCellFormatting;
                    return true;
                case "sectPrChange":
                    revisionType = WordReviewRevisionType.SectionFormatting;
                    return true;
                default:
                    revisionType = WordReviewRevisionType.Unknown;
                    return false;
            }
        }

        private static string? GetWordprocessingAttribute(OfficeXmlNode element, string localName) =>
            element.WAttr(localName) is { } value && !string.IsNullOrWhiteSpace(value) ? value : null;

        private static DateTime? ParseDate(string? value) {
            if (string.IsNullOrWhiteSpace(value)) {
                return null;
            }

            return DateTime.TryParse(value, out DateTime parsed) ? parsed : null;
        }

        private static string ReadReviewText(OfficeXmlNode element) => NormalizeText(WordXmlNodes.InnerText(element));

        private static string GetLocationText(OfficeXmlNode element) {
            OfficeXmlNode paragraph = element.Ancestor(W, "p");
            if (paragraph.Exists) return ReadReviewText(paragraph);
            OfficeXmlNode cell = element.Ancestor(W, "tc");
            if (cell.Exists) return ReadReviewText(cell);
            OfficeXmlNode table = element.Ancestor(W, "tbl");
            if (table.Exists) return ReadReviewText(table);

            string text = ReadReviewText(element.Parent.Exists ? element.Parent : element);
            return string.IsNullOrWhiteSpace(text) ? GetNearestPreviousText(element.Parent.Exists ? element.Parent : element) : text;
        }

        private static string GetNearestPreviousText(OfficeXmlNode element) {
            for (OfficeXmlNode current = element; current.Exists; current = current.Parent) {
                for (OfficeXmlNode previous = current.PreviousSibling; previous.Exists; previous = previous.PreviousSibling) {
                    string text = ReadReviewText(previous);
                    if (!string.IsNullOrWhiteSpace(text)) return text;
                }
            }
            return string.Empty;
        }

        private static WordReviewLocationKind MapLocationKind(WordFieldLocationKind locationKind) {
            switch (locationKind) {
                case WordFieldLocationKind.Header:
                    return WordReviewLocationKind.Header;
                case WordFieldLocationKind.Footer:
                    return WordReviewLocationKind.Footer;
                case WordFieldLocationKind.Footnote:
                    return WordReviewLocationKind.Footnote;
                case WordFieldLocationKind.Endnote:
                    return WordReviewLocationKind.Endnote;
                default:
                    return WordReviewLocationKind.Body;
            }
        }

        private static ReviewRoot[] GetReviewRoots(WordPartView mainPart) {
            var roots = new List<ReviewRoot>();
            int headerIndex = 0;
            int footerIndex = 0;

            foreach (WordFieldInventory.NodeFieldRoot root in WordFieldInventory.EnumerateFieldRoots(mainPart)) {
                WordReviewLocationKind locationKind = MapLocationKind(root.LocationKind);
                int orderBase;
                switch (locationKind) {
                    case WordReviewLocationKind.Header:
                        orderBase = ReviewHeaderOrderBase + (headerIndex++ * ReviewRelatedPartOrderStride);
                        break;
                    case WordReviewLocationKind.Footer:
                        orderBase = ReviewFooterOrderBase + (footerIndex++ * ReviewRelatedPartOrderStride);
                        break;
                    case WordReviewLocationKind.Footnote:
                        orderBase = ReviewFootnoteOrderBase;
                        break;
                    case WordReviewLocationKind.Endnote:
                        orderBase = ReviewEndnoteOrderBase;
                        break;
                    default:
                        orderBase = ReviewBodyOrderBase;
                        break;
                }

                roots.Add(new ReviewRoot(root.Root, locationKind, root.PartUri, orderBase));
            }

            return roots.ToArray();
        }

        private static int GetReviewDocumentOrder(WordReviewLocationKind? locationKind, int index) {
            int baseOrder;
            switch (locationKind) {
                case WordReviewLocationKind.Header:
                    baseOrder = ReviewHeaderOrderBase;
                    break;
                case WordReviewLocationKind.Footer:
                    baseOrder = ReviewFooterOrderBase;
                    break;
                case WordReviewLocationKind.Footnote:
                    baseOrder = ReviewFootnoteOrderBase;
                    break;
                case WordReviewLocationKind.Endnote:
                    baseOrder = ReviewEndnoteOrderBase;
                    break;
                default:
                    baseOrder = ReviewBodyOrderBase;
                    break;
            }

            return baseOrder + index;
        }

        private static bool IsInTable(OfficeXmlNode element) => element.Ancestor(W, "tbl").Exists;

        private static bool IsInContentControl(OfficeXmlNode element) => element.Ancestor(W, "sdt").Exists;

        private static bool IsInTextBox(OfficeXmlNode element) =>
            element.Ancestors().Any(ancestor => ancestor.LocalName is "txbxContent" or "textbox");

        private static bool ContainsIgnoreCase(string value, string search) =>
            value.IndexOf(search, StringComparison.OrdinalIgnoreCase) >= 0;

        private static string NormalizeText(string value) =>
            string.IsNullOrEmpty(value) ? string.Empty : string.Join(" ", value.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries));

        private sealed class ReviewRoot {
            internal ReviewRoot(OfficeXmlNode root, WordReviewLocationKind locationKind, string partUri, int orderBase) {
                Root = root;
                LocationKind = locationKind;
                PartUri = partUri;
                OrderBase = orderBase;
            }

            internal OfficeXmlNode Root { get; }

            internal WordReviewLocationKind LocationKind { get; }

            internal string PartUri { get; }

            internal int OrderBase { get; }
        }

        private sealed class CommentTargetInfo {
            internal CommentTargetInfo(
                string text,
                WordReviewLocationKind locationKind,
                string partUri,
                bool isInTable,
                bool isInContentControl,
                bool isInTextBox,
                int documentOrder) {
                Text = text;
                LocationKind = locationKind;
                PartUri = partUri;
                IsInTable = isInTable;
                IsInContentControl = isInContentControl;
                IsInTextBox = isInTextBox;
                DocumentOrder = documentOrder;
            }

            internal string Text { get; }

            internal WordReviewLocationKind LocationKind { get; }

            internal string PartUri { get; }

            internal bool IsInTable { get; }

            internal bool IsInContentControl { get; }

            internal bool IsInTextBox { get; }

            internal int DocumentOrder { get; }
        }
    }
}
