using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.LegacyPpt.Write;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint {
    public sealed partial class PowerPointDocument {
        private static bool IsCommentPart(FeaturePart part) =>
            part.Name.IndexOf("/ppt/comments/", StringComparison.OrdinalIgnoreCase) >= 0 ||
            part.Name.IndexOf("/ppt/commentAuthors", StringComparison.OrdinalIgnoreCase) >= 0 ||
            part.Name.IndexOf("/ppt/persons/", StringComparison.OrdinalIgnoreCase) >= 0 ||
            part.ContentType.IndexOf("presentationml.comments", StringComparison.OrdinalIgnoreCase) >= 0 ||
            part.ContentType.IndexOf("presentationml.commentAuthors", StringComparison.OrdinalIgnoreCase) >= 0 ||
            part.ContentType.IndexOf("presentationml.person", StringComparison.OrdinalIgnoreCase) >= 0;

        private static bool HasUnsupportedCommentMarkup(FeaturePart part) {
            bool classic = part.RelationshipType is ClassicAuthorsRelationship or ClassicCommentsRelationship;
            bool modern = part.RelationshipType is ModernReviewAuthorsRelationship or ModernReviewCommentsRelationship;
            if (!classic && !modern) return true;
            OfficeXmlNode root = part.Part.Root;
            if (root.IsNone) return true;
            for (OfficeXmlNode node = root; node.Exists; node = NextFeatureElement(node, root)) {
                if (node.IsExtensionMarkup()) return true;
                if (modern && node.Is(FeatureDrawing, node.LocalName)) {
                    if (node.Attributes().Any(attribute => !IsCommonCommentAttribute(attribute) && attribute.NamespaceUri.Length != 0)) return true;
                    continue;
                }
                string? allowed = classic && node.Is(FeaturePresentation, node.LocalName)
                    ? node.LocalName switch {
                        "cmAuthorLst" or "cmLst" or "text" => string.Empty,
                        "cmAuthor" => "id name initials lastIdx clrIdx",
                        "cm" => "authorId dt idx",
                        "pos" => "x y",
                        _ => null
                    }
                    : modern && node.Is(ModernReviewNamespace, node.LocalName) ? node.LocalName switch {
                        "authorLst" or "cmLst" or "replyLst" or "unknownAnchor" or "txBody" => string.Empty,
                        "author" => "id name initials userId providerId",
                        "cm" => "id authorId status created tags likes startDate dueDate assignedTo complete priority title",
                        "reply" => "id authorId status created tags likes",
                        "pos" => "x y",
                        _ => null
                    } : null;
                if (allowed == null || HasOtherCommentAttributes(node, allowed)) return true;
            }
            return false;
        }

        private static bool HasOtherCommentAttributes(OfficeXmlNode node, string allowed) {
            string[] names = allowed.Split(' ');
            foreach (OfficeXmlAttribute attribute in node.Attributes()) {
                if (!IsCommonCommentAttribute(attribute) &&
                    (attribute.NamespaceUri.Length != 0 || !names.Contains(attribute.LocalName, StringComparer.Ordinal))) return true;
            }
            return false;
        }

        private static bool IsCommonCommentAttribute(OfficeXmlAttribute attribute) =>
            attribute.NamespaceUri == "http://schemas.openxmlformats.org/markup-compatibility/2006"
                && attribute.LocalName is "Ignorable" or "MustUnderstand" or "ProcessContent" or "PreserveElements" or "PreserveAttributes" ||
            attribute.NamespaceUri == "http://www.w3.org/XML/1998/namespace" && attribute.LocalName == "space";

        private bool HasEditableCommentGraph() =>
            HasEditableClassicCommentGraph() && HasEditableModernCommentGraph();

        private bool HasEditableClassicCommentGraph() {
            const int p = OfficeXmlNamespaces.PresentationML;
            PowerPointPartRef authors = PresentationPartRef.RelatedPart(ClassicAuthorsRelationship);
            OfficeXmlNode list = ReadInspectionRoot(authors);
            if (!authors.IsNone && !list.Is(p, "cmAuthorLst")) return false;
            var authorIndexes = new Dictionary<uint, uint>();
            var identities = new HashSet<string>(StringComparer.Ordinal);
            foreach (OfficeXmlNode author in list.Children(p, "cmAuthor")) {
                if (author.UInt32Attribute("id") is not uint id
                    || author.UInt32Attribute("lastIdx") is not uint index
                    || authorIndexes.ContainsKey(id)
                    || !LegacyPptWriter.HasCanonicalClassicAuthorColorIndex(author)
                    || !LegacyPptWriter.TryGetBinaryCompatibleClassicAuthorIdentity(author, out _, out _, out string identity)
                    || !identities.Add(identity)) return false;
                authorIndexes.Add(id, index);
            }

            var keys = new HashSet<(uint Author, uint Index)>();
            var maximumIndexes = new Dictionary<uint, uint>();
            foreach (PowerPointSlide slide in Slides) {
                PowerPointPartRef comments = slide.PartRef.RelatedPart(ClassicCommentsRelationship);
                if (comments.IsNone) continue;
                list = ReadInspectionRoot(comments);
                if (!list.Is(p, "cmLst")) return false;
                foreach (OfficeXmlNode comment in list.Children(p, "cm")) {
                    OfficeXmlNode position = comment.Child(p, "pos");
                    OfficeXmlNode text = comment.Child(p, "text");
                    if (comment.UInt32Attribute("authorId") is not uint authorId
                        || comment.UInt32Attribute("idx") is not uint index
                        || index > int.MaxValue
                        || ReadReviewDate(comment, "dt") == null
                        || position.Int64Attribute("x") is not (>= int.MinValue and <= int.MaxValue)
                        || position.Int64Attribute("y") is not (>= int.MinValue and <= int.MaxValue)
                        || text.IsNone || text.InnerText.Length > 32000 || text.InnerText.IndexOf('\0') >= 0
                        || !authorIndexes.ContainsKey(authorId) || !keys.Add((authorId, index))) return false;
                    if (!maximumIndexes.TryGetValue(authorId, out uint maximum) || index > maximum) {
                        maximumIndexes[authorId] = index;
                    }
                }
            }

            return authorIndexes.Count == maximumIndexes.Count && authorIndexes.All(author =>
                LegacyPptWriter.HasCanonicalClassicAuthorLastIndex(author.Key, author.Value, maximumIndexes));
        }

        private bool HasEditableModernCommentGraph() {
            var authorIds = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (PowerPointPartRef part in PresentationPartRef.RelatedParts(ModernReviewAuthorsRelationship)) {
                OfficeXmlNode authorList = ReadInspectionRoot(part);
                if (!authorList.Is(ModernReviewNamespace, "authorLst")) return false;
                foreach (OfficeXmlNode author in authorList.Children()) {
                    if (!author.Is(ModernReviewNamespace, "author")) continue;
                    string? id = author.Attribute("id");
                    if (string.IsNullOrWhiteSpace(id) || string.IsNullOrWhiteSpace(author.Attribute("name"))
                        || !authorIds.Add(id!)) return false;
                }
            }

            var commentIds = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var referencedAuthors = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (PowerPointSlide slide in Slides) {
                foreach (PowerPointPartRef part in slide.PartRef.RelatedParts(ModernReviewCommentsRelationship)) {
                    OfficeXmlNode list = ReadInspectionRoot(part);
                    if (!list.Is(ModernReviewNamespace, "cmLst")) return false;
                    foreach (OfficeXmlNode comment in list.Children()) {
                        if (!comment.Is(ModernReviewNamespace, "cm")) continue;
                        if (!HasEditableModernCommentFields(comment, authorIds, commentIds, referencedAuthors)) return false;
                        OfficeXmlNode position = comment.Child(ModernReviewNamespace, "pos");
                        if (position.Exists && (position.Int64Attribute("x") is not long x
                            || position.Int64Attribute("y") is not long y
                            || !PowerPointDrawingValueValidator.IsCoordinateInRange(x)
                            || !PowerPointDrawingValueValidator.IsCoordinateInRange(y))) return false;
                        if (!HasEditableModernCommentReplies(comment, authorIds, commentIds, referencedAuthors)) return false;
                    }
                }
            }
            return authorIds.SetEquals(referencedAuthors);
        }

        private static bool HasEditableModernCommentReplies(OfficeXmlNode comment, HashSet<string> authorIds,
            HashSet<string> commentIds, HashSet<string> referencedAuthors) {
            OfficeXmlNode replies = default;
            foreach (OfficeXmlNode child in comment.Children()) {
                if (!child.Is(ModernReviewNamespace, "replyLst")) continue;
                if (replies.Exists) return false;
                replies = child;
            }

            for (OfficeXmlNode item = comment.FirstChild; item.Exists;
                 item = NextFeatureElement(item, comment, descend: !item.IsExtensionMarkup())) {
                if (item.Is(ModernReviewNamespace, "reply") &&
                    (item.Parent != replies || !HasEditableModernCommentFields(item, authorIds, commentIds, referencedAuthors))) return false;
            }
            return true;
        }

        private static bool HasEditableModernCommentFields(OfficeXmlNode comment, HashSet<string> authorIds,
            HashSet<string> commentIds, HashSet<string> referencedAuthors) {
            string? id = comment.Attribute("id");
            string? author = comment.Attribute("authorId");
            if (string.IsNullOrWhiteSpace(id) || string.IsNullOrWhiteSpace(author)
                || string.IsNullOrWhiteSpace(comment.Attribute("status"))
                || ReadReviewDate(comment, "created") == null
                || !HasPlainModernCommentTextBody(comment.Child(ModernReviewNamespace, "txBody"))
                || !authorIds.Contains(author!) || !commentIds.Add(id!)) return false;
            referencedAuthors.Add(author!);
            return true;
        }

        private static bool HasPlainModernCommentTextBody(OfficeXmlNode body) {
            const int a = OfficeXmlNamespaces.DrawingML;
            int properties = 0, listStyle = 0;
            foreach (OfficeXmlNode child in body.Children()) {
                if (child.Is(a, "bodyPr")) properties++;
                else if (child.Is(a, "lstStyle")) listStyle++;
                else if (child.Is(a, "p")) {
                    OfficeXmlNode run = child.FirstChild;
                    if (!run.IsNone && (!run.Is(a, "r") || run.NextSibling.Exists ||
                        !run.FirstChild.Is(a, "t") || run.FirstChild.NextSibling.Exists)) return false;
                } else return false;
            }
            return properties == 1 && listStyle == 1;
        }
    }
}
