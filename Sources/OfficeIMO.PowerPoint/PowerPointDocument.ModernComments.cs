using System.Text;
using System.Xml;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint {
    public sealed partial class PowerPointDocument {
        private const string ModernCommentContentType = "application/vnd.ms-powerpoint.comments+xml";
        private const string ModernAuthorsContentType = "application/vnd.ms-powerpoint.authors+xml";

        /// <summary>Returns editable modern comments for a slide.</summary>
        public IReadOnlyList<PowerPointModernComment> GetModernComments(PowerPointSlide slide) {
            EnsureCommentSlide(slide);
            return ModernCommentParts(slide).SelectMany(part => ModernReviewChildren(part.Root, "cm")
                .Select(comment => new PowerPointModernComment(this, slide, part, comment))).ToArray();
        }

        /// <summary>Adds a modern threaded comment to a slide.</summary>
        public PowerPointModernComment AddModernComment(PowerPointSlide slide,
            PowerPointCommentAuthor author, string text,
            PowerPointModernCommentStatus status = PowerPointModernCommentStatus.Active,
            OfficeLength x = default, OfficeLength y = default, DateTime? created = null) {
            EnsureCommentSlide(slide);
            ArgumentNullException.ThrowIfNull(author);
            ValidateCommentText(text);
            ValidateModernCommentPosition(x.ToEmus(), nameof(x));
            ValidateModernCommentPosition(y.ToEmus(), nameof(y));
            string statusToken = ModernStatusToken(status);
            string? authorId = GetOrCreateModernCommentAuthorId(author);
            PowerPointPartRef owner = slide.PartRef;
            PowerPointPartRef part = owner.RelatedPart(ModernReviewCommentsRelationship);
            if (part.IsNone || part.Root.IsNone) part = EnsureModernCommentPart(slide, part);
            OfficeXmlNode list = part.Root;
            if (!list.Is(ModernReviewNamespace, "cmLst")) throw new InvalidDataException("The comment part has no comment list.");
            OfficeXmlNode comment = CreateModernReviewRecord(list, "cm", authorId, statusToken, created);
            AppendModernReviewElement(comment, "unknownAnchor");
            OfficeXmlNode position = AppendModernReviewElement(comment, "pos");
            position.SetInt64Attribute("x", x.ToEmus());
            position.SetInt64Attribute("y", y.ToEmus());
            WriteNewModernCommentText(comment, text);
            EnsureModernCommentRelationship(owner, part);
            comment = list.InsertBefore(comment, ModernReviewChild(list, "extLst"));
            part.MarkEdited();
            return new PowerPointModernComment(this, slide, part, comment);
        }

        private IEnumerable<PowerPointPartRef> ModernCommentParts(PowerPointSlide slide) =>
            slide.PartRef.RelatedParts(ModernReviewCommentsRelationship);

        private IEnumerable<(PowerPointPartRef Part, OfficeXmlNode Author)> ModernCommentAuthors() =>
            PresentationPartRef.RelatedParts(ModernReviewAuthorsRelationship)
                .SelectMany(part => ModernReviewChildren(part.Root, "author").Select(author => (part, author)));

        internal string? GetOrCreateModernCommentAuthorId(PowerPointCommentAuthor author) {
            ValidateCommentAuthorIdentity(author);
            string userId = author.UserId ?? author.Name;
            string provider = author.ProviderId ?? "OfficeIMO";
            OfficeXmlNode[] authors = ModernCommentAuthors().Select(entry => entry.Author).ToArray();
            OfficeXmlNode match = authors.FirstOrDefault(candidate => MatchesAuthor(candidate, author.UserId, author.ProviderId));
            if (match.IsNone) match = authors.FirstOrDefault(candidate => MatchesAuthor(candidate, userId, provider));
            if (!match.IsNone) return match.Attribute("id");

            PowerPointPartRef part = PresentationPartRef.RelatedPart(ModernReviewAuthorsRelationship);
            if (part.IsNone || part.Root.IsNone) part = EnsureModernAuthorPart(part);
            OfficeXmlNode list = part.Root;
            if (!list.Is(ModernReviewNamespace, "authorLst")) throw new InvalidDataException("The review part has no author list.");
            OfficeXmlNode node = CreateModernReviewElement(list, "author");
            string id = CreateModernCommentId();
            node.SetAttribute("id", id);
            node.SetAttribute("name", author.Name);
            node.SetAttribute("initials", author.ModernInitials);
            node.SetAttribute("userId", userId);
            node.SetAttribute("providerId", provider);
            list.InsertBefore(node, ModernReviewChild(list, "extLst"));
            part.MarkEdited();
            return id;

            bool MatchesAuthor(OfficeXmlNode candidate, string? user, string? providerId) =>
                candidate.Attribute("name") == author.Name &&
                candidate.Attribute("initials") == author.ModernInitials &&
                candidate.Attribute("userId") == user && candidate.Attribute("providerId") == providerId;
        }

        internal PowerPointCommentAuthor ResolveModernCommentAuthor(string? authorId) {
            OfficeXmlNode match = ModernCommentAuthors().Select(entry => entry.Author)
                .FirstOrDefault(author => string.Equals(author.Attribute("id"), authorId, StringComparison.OrdinalIgnoreCase));
            return match.IsNone
                ? new PowerPointCommentAuthor("Unknown")
                : PowerPointCommentAuthor.FromImportedModern(match.Attribute("name") ?? "Unknown",
                    match.Attribute("initials"), match.Attribute("userId"), match.Attribute("providerId"));
        }

        internal void RemoveModernCommentAuthorIfUnused(string? authorId) {
            if (string.IsNullOrWhiteSpace(authorId)) return;
            bool inUse = Slides.SelectMany(ModernCommentParts)
                .SelectMany(part => ModernReviewChildren(part.Root, "cm")).Any(comment =>
                    HasAuthor(comment) || ModernReviewChildren(ModernReviewChild(comment, "replyLst"), "reply").Any(HasAuthor));
            if (inUse) return;

            PowerPointPartRef presentation = PresentationPartRef;
            foreach (PowerPointPartRef part in presentation.RelatedParts(ModernReviewAuthorsRelationship).ToArray()) {
                OfficeXmlNode root = part.Root;
                OfficeXmlNode author = ModernReviewChildren(root, "author")
                    .FirstOrDefault(candidate => string.Equals(candidate.Attribute("id"), authorId, StringComparison.OrdinalIgnoreCase));
                if (author.Exists) {
                    author.Remove();
                    part.MarkEdited();
                }
                if (root.IsNone || IsEmptyReviewContainer(root)) {
                    string? id = presentation.RelationshipIdOf(part, ModernReviewAuthorsRelationship);
                    if (id != null) presentation.RemoveRelationshipIfUnused(id, default, deleteDetachedGraph: true);
                }
            }
            bool HasAuthor(OfficeXmlNode node) => string.Equals(node.Attribute("authorId"), authorId, StringComparison.OrdinalIgnoreCase);
        }

        private PowerPointPartRef CreateModernReviewPart(OfficeOpcEditablePackage package, PowerPointPartRef owner,
            string relationship, string contentType, string partName, string root) {
            string part = UniquePartName(package, contentType, PartDirectory(PresentationPartRef.Name) + partName);
            int modern = package.Namespaces.GetId(ModernReviewNamespace);
            OfficeXmlTree tree = package.CreateXmlPart(part, contentType, modern, root);
            tree.DeclareNamespace(tree.Root, "p188", ModernReviewNamespace);
            package.AddRelationship(owner.Name, relationship, part, id: OfficeOpcEditablePackage.RandomRelationshipId());
            PackageStructureChanged();
            return PowerPointPartRef.Package(this, part);
        }

        internal static bool IsEmptyReviewContainer(OfficeXmlNode node, bool allowUri = false) =>
            node.Exists && !HasReviewContent(node) && node.Tree?.HasCommentsOrInstructions() != true &&
            !node.Attributes().Any(attribute =>
                attribute.NamespaceUri != "http://www.w3.org/2000/xmlns/" &&
                !(allowUri && attribute.NamespaceUri.Length == 0 && attribute.LocalName == "uri"));

        private static bool HasReviewContent(OfficeXmlNode node) {
            if (node.Tree is not { } tree) return node.ChildNodes().Count != 0;
            for (int child = tree.FirstChildOf(node.Node); child != OfficeXmlTree.NoNode; child = tree.NextSiblingOf(child)) {
                if (tree.KindOf(child) != OfficeXmlTreeNodeKind.Text || tree.IsCData(child) ||
                    tree.GetText(child).Any(character => character is not (' ' or '\t' or '\r' or '\n'))) return true;
            }
            return false;
        }

        internal static OfficeXmlNode ModernReviewChild(OfficeXmlNode parent, string name) => parent.Child(ModernReviewNamespace, name);

        internal static IEnumerable<OfficeXmlNode> ModernReviewChildren(OfficeXmlNode parent, string name) {
            foreach (OfficeXmlNode child in parent.Children()) {
                if (child.Is(ModernReviewNamespace, name)) yield return child;
            }
        }

        internal static OfficeXmlNode CreateModernReviewElement(OfficeXmlNode parent, string name) =>
            parent.CreateElement(ModernReviewNamespace, name, "p188");

        internal static OfficeXmlNode AppendModernReviewElement(OfficeXmlNode parent, string name) =>
            parent.Append(CreateModernReviewElement(parent, name));

        internal static OfficeXmlNode CreateModernReviewRecord(OfficeXmlNode parent, string name,
            string? author, string status, DateTime? created) {
            OfficeXmlNode record = CreateModernReviewElement(parent, name);
            record.SetAttribute("id", CreateModernCommentId());
            record.SetAttribute("authorId", author);
            record.SetAttribute("status", status);
            record.SetAttribute("created", XmlConvert.ToString(created ?? DateTime.UtcNow, XmlDateTimeSerializationMode.RoundtripKind));
            return record;
        }

        internal static string GetModernCommentText(OfficeXmlNode element) {
            const int d = OfficeXmlNamespaces.DrawingML;
            var result = new StringBuilder();
            bool first = true;
            foreach (OfficeXmlNode paragraph in ModernReviewChild(element, "txBody").Children(d, "p")) {
                if (!first) result.Append('\n');
                first = false;
                for (OfficeXmlNode item = paragraph.FirstChild; item.Exists;
                    item = NextFeatureElement(item, paragraph, descend: !item.IsExtensionMarkup())) {
                    if (item.Is(d, "t")) result.Append(item.InnerText);
                    else if (item.Is(d, "br")) result.Append('\n');
                }
            }
            return result.ToString();
        }

        internal static void SetModernCommentText(OfficeXmlNode element, string text) {
            OfficeXmlNode body = ModernReviewChild(element, "txBody");
            if (body.IsNone) {
                WriteNewModernCommentText(element, text);
                return;
            }
            if (!HasPlainModernCommentTextBody(body)) throw new NotSupportedException(
                "Rich modern comment text cannot be replaced without discarding its formatting.");
            body.RemoveChildren(OfficeXmlNamespaces.DrawingML, "p");
            WriteModernCommentParagraphs(body, text);
        }

        internal static void WriteNewModernCommentText(OfficeXmlNode element, string text) {
            OfficeXmlNode body = element.InsertBefore(CreateModernReviewElement(element, "txBody"), ModernReviewChild(element, "extLst"));
            const int d = OfficeXmlNamespaces.DrawingML;
            body.AppendNew(d, "bodyPr");
            body.AppendNew(d, "lstStyle");
            WriteModernCommentParagraphs(body, text);
        }

        private static void WriteModernCommentParagraphs(OfficeXmlNode body, string text) {
            const int d = OfficeXmlNamespaces.DrawingML;
            foreach (string line in text.Replace("\r\n", "\n").Replace('\r', '\n').Split('\n')) {
                OfficeXmlNode paragraph = body.AppendNew(d, "p");
                if (line.Length != 0) paragraph.AppendNew(d, "r").AppendNew(d, "t").SetInnerText(line);
            }
        }

        internal static PowerPointModernCommentStatus ParseModernStatus(string? status) => status switch {
            null or "active" => PowerPointModernCommentStatus.Active,
            "resolved" => PowerPointModernCommentStatus.Resolved,
            "closed" => PowerPointModernCommentStatus.Closed,
            _ => throw new FormatException("Unsupported modern comment status '" + status + "'.")
        };

        internal static string ModernStatusToken(PowerPointModernCommentStatus status) => status switch {
            PowerPointModernCommentStatus.Active => "active",
            PowerPointModernCommentStatus.Resolved => "resolved",
            PowerPointModernCommentStatus.Closed => "closed",
            _ => throw new ArgumentOutOfRangeException(nameof(status))
        };
    }
}
