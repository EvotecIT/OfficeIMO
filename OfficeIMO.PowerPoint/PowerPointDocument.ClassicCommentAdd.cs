using System.Xml;
using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.LegacyPpt.Internal;

namespace OfficeIMO.PowerPoint {
    public sealed partial class PowerPointDocument {
        private const string ClassicCommentContentType = "application/vnd.openxmlformats-officedocument.presentationml.comments+xml";
        private const string ClassicAuthorContentType = "application/vnd.openxmlformats-officedocument.presentationml.commentAuthors+xml";
        private HashSet<OfficeXmlTree>? _validatedClassicCommentParts;
        private Dictionary<OfficeXmlNode, DateTime>? _nonUtcClassicCommentDates;
        private Dictionary<OfficeXmlNode, string>? _classicCommentTextWithCarriageReturns;
        private Dictionary<OfficeXmlTree, (int Version, IReadOnlyList<OfficeOpcRelationship> Links, bool XmlValidated)>? _classicCommentMutationLinks;

        private void ResetClassicCommentAddValidation() {
            _validatedClassicCommentParts = null;
            _classicCommentMutationLinks = null;
            _classicCommentGraph = null;
            _validatedClassicCommentSlideXml = null;
            _validatedClassicCommentSlideTrees = null;
        }

        private OfficeOpcEditablePackage? GetEditableClassicCommentPackage(PowerPointSlide slide) {
            ThrowIfDisposed();
            ArgumentNullException.ThrowIfNull(slide);
            if (EditablePackage is not { } package) return null;
            if (slide.OwnerDocument != this || slide.RemovedFromPackage) {
                throw new ArgumentException("The slide does not belong to this presentation.", nameof(slide));
            }
            if (slide.PackagePartName is not { } part) return null;
            if (package.PartExists(part) && !string.Equals(package.GetContentType(part), SlideContentType, StringComparison.OrdinalIgnoreCase))
                throw new InvalidDataException("The presentation slide list contains an invalid slide reference.");
            return CanReadClassicCommentsInPackage(package) && GetPackageSlideEntry(part) != null ? package : null;
        }

        private PowerPointClassicComment? TryAddPackageClassicComment(OfficeOpcEditablePackage package, PowerPointSlide slide,
            PowerPointCommentAuthor author, string text, long x, long y, DateTime? created) {
            string main;
            string slideName = slide.PackagePartName!;
            string? authorsPart;
            string? commentPart = null;
            string? newCommentsRelId = null;
            string? newAuthorsRelId = null;
            string? newCommentTarget = null;
            int? initialCommentPartCount = null;
            bool foundSlide = false;
            OfficeXmlNode authors, comments = default, matching;
            uint authorId;
            (uint Next, uint Last) indexes;
            try {
                if (_packageSlideEntries is not { } slides ||
                    !TryReadClassicCommentMutationPart(package, slides.Main, ClassicAuthorsRelationship, "cmAuthorLst",
                        out var mainLinks, out authorsPart, out authors)) return null;
                main = slides.Main;
                if (!TryFindClassicCommentAuthor(authors, author, out matching, out authorId)) return null;

                var usedIndexes = new HashSet<uint>();
                var linkedParts = new HashSet<string>(OfficeAsciiIgnoreCaseComparer.Instance);
                IReadOnlyList<OfficeOpcRelationship>? targetLinks = null;
                foreach ((_, _, string part) in slides.Entries) {
                    if (!TryReadClassicCommentMutationPart(package, part, ClassicCommentsRelationship, "cmLst",
                        out var links, out string? entryPart, out OfficeXmlNode entries)) return null;
                    if (entryPart != null) linkedParts.Add(PartIdentity(entryPart));
                    if (PartIdentity(part).Equals(PartIdentity(slideName), StringComparison.OrdinalIgnoreCase)) {
                        foundSlide = true;
                        targetLinks = links;
                        commentPart = entryPart;
                        comments = entries;
                    }
                    foreach (OfficeXmlNode entry in entries.Children(ClassicCommentNamespace, "cm")) {
                        if (!IsClassicCommentMarkup(entry)) return null;
                        if (ReadClassicUnsigned(entry, "authorId") == authorId && ReadClassicUnsigned(entry, "idx") is { } index) {
                            usedIndexes.Add(index);
                        }
                    }
                }
                if (!foundSlide || targetLinks == null ||
                    package.CountParts(ClassicAuthorContentType, includeDeleted: false) != (authorsPart == null ? 0 : 1)) return null;
                int storedCommentParts = package.CountParts(ClassicCommentContentType, includeDeleted: false);
                if (storedCommentParts != linkedParts.Count) {
                    using var graph = LegacyPptPackageView.Inspect(this);
                    // Unreachable parts keep their bytes and names without advancing the comment part sequence.
                    if (graph.PresentationParts.Any(part => part.Definition.Markup && part.RelationshipType == ClassicCommentsRelationship &&
                        !linkedParts.Contains(PartIdentity(part.View.Name)))) return null;
                    initialCommentPartCount = package.CountParts(ClassicCommentContentType) - storedCommentParts + linkedParts.Count;
                }
                if (authorsPart == null) newAuthorsRelId = ReservePackageMutationRelationshipId(mainLinks!);
                if (commentPart == null) {
                    newCommentsRelId = ReservePackageMutationRelationshipId(targetLinks);
                    newCommentTarget = OfficeOpcPartNames.ResolveRelationshipTarget(OfficeOpcPartNames.GetRelationshipsPartName(slideName),
                        "../comments/comment.xml");
                    if (newCommentTarget == null) return null;
                }
                indexes = FindClassicCommentIndexes(usedIndexes, matching.IsNone ? null : ReadClassicUnsigned(matching, "lastIdx"));
            } catch (Exception exception) when (exception is XmlException or InvalidDataException or FormatException or OverflowException) {
                return null;
            }

            ValidateClassicCommentAuthor(author);
            if (newAuthorsRelId != null) {
                string directory = main.Substring(0, main.LastIndexOf('/') + 1);
                authorsPart = UniquePartName(package, ClassicAuthorContentType, directory + "commentAuthors.xml");
            }
            if (newCommentsRelId != null) {
                string target = newCommentTarget!;
                commentPart = NextPartName(package, ClassicCommentContentType, target.Substring(0, target.Length - 4), ".xml", initialCommentPartCount);
            }

            if (newAuthorsRelId != null) {
                authors = CreateClassicCommentPart(package, main, authorsPart!, ClassicAuthorContentType,
                    ClassicAuthorsRelationship, "cmAuthorLst", newAuthorsRelId);
            }
            if (matching.IsNone) AppendClassicCommentAuthor(authors, author, authorId, indexes.Last);
            else matching.SetUInt32Attribute("lastIdx", indexes.Last);
            if (newCommentsRelId != null) {
                comments = CreateClassicCommentPart(package, slideName, commentPart!, ClassicCommentContentType,
                    ClassicCommentsRelationship, "cmLst", newCommentsRelId);
            }

            OfficeXmlNode comment = CreateClassicCommentElement(comments, "cm");
            comment.SetUInt32Attribute("authorId", authorId);
            SetClassicCommentCreated(comment, created ?? DateTime.UtcNow);
            comment.SetUInt32Attribute("idx", indexes.Next);
            OfficeXmlNode position = CreateClassicCommentElement(comment, "pos");
            position.SetInt64Attribute("x", x);
            position.SetInt64Attribute("y", y);
            comment.Append(position);
            OfficeXmlNode content = CreateClassicCommentElement(comment, "text");
            SetClassicCommentText(comment, content, text);
            comment.Append(content);
            comments.InsertBefore(comment, comments.Child(ClassicCommentNamespace, "extLst"));

            if (newAuthorsRelId != null || newCommentsRelId != null) InvalidatePackageRelationships();
            MarkPackageEdited();
            return new PowerPointClassicComment(this, slide, commentPart!, comment);
        }

        internal DateTime? ReadClassicCommentCreated(OfficeXmlNode comment) {
            if (_nonUtcClassicCommentDates?.TryGetValue(comment, out DateTime assigned) == true) return assigned;
            string? text = comment.Attribute("dt");
            if (text == string.Empty) throw new InvalidOperationException("The classic comment's creation timestamp has no value.");
            return text == null ? null : XmlConvert.ToDateTime(text, XmlDateTimeSerializationMode.Utc);
        }

        internal void SetClassicCommentCreated(OfficeXmlNode comment, DateTime value) {
            comment.SetAttribute("dt", XmlConvert.ToString(value, XmlDateTimeSerializationMode.Utc));
            if (value.Kind != DateTimeKind.Utc) {
                (_nonUtcClassicCommentDates ??= new Dictionary<OfficeXmlNode, DateTime>())[comment] = value;
            } else {
                _nonUtcClassicCommentDates?.Remove(comment);
            }
        }

        internal void SetClassicCommentText(OfficeXmlNode comment, OfficeXmlNode element, string text) {
            if (text.IndexOf('\r') < 0) {
                _classicCommentTextWithCarriageReturns?.Remove(comment);
                element.SetInnerText(text);
                return;
            }
            (_classicCommentTextWithCarriageReturns ??= new Dictionary<OfficeXmlNode, string>())[comment] = text;
            element.SetInnerText(text.Replace("\r\n", "\n").Replace('\r', '\n'));
        }

        internal string? AssignedClassicCommentText(OfficeXmlNode comment) =>
            _classicCommentTextWithCarriageReturns?.TryGetValue(comment, out string? text) == true ? text : null;

        private static bool TryFindClassicCommentAuthor(OfficeXmlNode authors, PowerPointCommentAuthor identity,
            out OfficeXmlNode matching, out uint authorId) {
            matching = default;
            authorId = 0U;
            var usedIds = new HashSet<uint>();
            foreach (OfficeXmlNode entry in authors.Children(ClassicCommentNamespace, "cmAuthor")) {
                if (!IsClassicCommentMarkup(entry)) return false;
                uint? id = ReadClassicUnsigned(entry, "id");
                if (id.HasValue) usedIds.Add(id.Value);
                if (matching.IsNone && entry.Attribute("name") == identity.Name && entry.Attribute("initials") == identity.ClassicInitials) {
                    matching = entry;
                }
            }

            if (matching.IsNone) {
                authorId = FindAvailableUInt32Id(usedIds, 0U, "classic-comment-author");
            } else {
                uint? id = ReadClassicUnsigned(matching, "id");
                if (!id.HasValue) return false;
                authorId = id.Value;
            }
            return true;
        }

        private static void AppendClassicCommentAuthor(OfficeXmlNode authors, PowerPointCommentAuthor author, uint id, uint lastIndex) {
            OfficeXmlNode entry = CreateClassicCommentElement(authors, "cmAuthor");
            entry.SetUInt32Attribute("id", id);
            entry.SetAttribute("name", author.Name);
            entry.SetAttribute("initials", author.ClassicInitials);
            entry.SetUInt32Attribute("lastIdx", lastIndex);
            entry.SetUInt32Attribute("clrIdx", id);
            authors.InsertBefore(entry, authors.Child(ClassicCommentNamespace, "extLst"));
        }

        internal static OfficeXmlNode CreateClassicCommentElement(OfficeXmlNode parent, string localName) {
            OfficeXmlTree tree = parent.Tree!;
            string uri = tree.Namespaces.GetUriById(tree.UriIdOf(parent.Node));
            return parent.CreateElement(uri, localName, "p");
        }

        private bool TryReadClassicCommentMutationPart(OfficeOpcEditablePackage package, string owner, string relationship,
            string rootName, out IReadOnlyList<OfficeOpcRelationship>? links, out string? partName, out OfficeXmlNode root) {
            partName = null;
            root = default;
            links = ReadClassicCommentMutationLinks(package, owner);
            return links != null && TryFindClassicCommentPart(package, links, relationship, rootName, out partName, out root) &&
                IsValidClassicCommentMutationPart(package, partName, root);
        }

        private static uint? ReadClassicUnsigned(OfficeXmlNode node, string attribute) =>
            node.Attribute(attribute) is { } value ? XmlConvert.ToUInt32(value) : null;

        private IReadOnlyList<OfficeOpcRelationship>? ReadClassicCommentMutationLinks(OfficeOpcEditablePackage package, string? owner,
            bool validateXml = false) {
            string part = OfficeOpcPartNames.GetRelationshipsPartName(owner);
            if (!package.PartExists(part)) return Array.Empty<OfficeOpcRelationship>();
            if (package.GetContentType(part) != OfficeOpcEditablePackage.RelationshipContentType || GetPackageXml(part) is not { } tree) return null;
            var cached = default((int Version, IReadOnlyList<OfficeOpcRelationship> Links, bool XmlValidated));
            bool validCache = _classicCommentMutationLinks?.TryGetValue(tree, out cached) == true && cached.Version == tree.Version;
            if (validCache && (!validateXml || cached.XmlValidated)) return cached.Links;
            IReadOnlyList<OfficeOpcRelationship>? links = validCache ? cached.Links :
                ReadPackageMutationRelationships(package, owner, requireTransitionalTypes: !_strictSource);
            if (links == null) return null;
            if (validateXml) {
                using Stream stream = package.OpenPartContentStream(part, default);
                PowerPointXmlReader.ValidatePackagePartXml(stream);
            }
            _classicCommentMutationLinks ??= new Dictionary<OfficeXmlTree, (int, IReadOnlyList<OfficeOpcRelationship>, bool)>();
            _classicCommentMutationLinks[tree] = (tree.Version, links, validateXml);
            return links;
        }

        private bool IsValidClassicCommentMutationPart(OfficeOpcEditablePackage package, string? partName, OfficeXmlNode root) {
            if (partName == null) return true;
            if (root.Tree is not { } tree) return false;
            if (_validatedClassicCommentParts?.Contains(tree) == true) return true;
            ValidateClassicCommentMarkup(package, partName, root);
            return true;
        }

        internal void ValidateClassicCommentMarkup(OfficeOpcEditablePackage package, string partName, OfficeXmlNode root) {
            OfficeXmlTree tree = root.Tree ?? throw new InvalidDataException("The classic comment part has no root element.");
            if (_validatedClassicCommentParts?.Contains(tree) == true) return;
            using Stream part = package.OpenPartContentStream(partName, default);
            PowerPointXmlReader.ValidatePackagePartXml(part);
            _validatedClassicCommentParts ??= new HashSet<OfficeXmlTree>();
            _validatedClassicCommentParts.Add(tree);
        }

        private OfficeXmlNode CreateClassicCommentPart(OfficeOpcEditablePackage package, string owner, string part,
            string contentType, string relationship, string root, string id) {
            OfficeXmlTree tree = package.CreateXmlPart(part, contentType, ClassicCommentNamespace, root);
            package.AddRelationship(owner, relationship, part, id: id);
            EnsurePackageRelationshipContentType(package, owner);
            _validatedClassicCommentParts ??= new HashSet<OfficeXmlTree>();
            _validatedClassicCommentParts.Add(tree);
            return new OfficeXmlNode(tree, tree.Root);
        }
    }
}
