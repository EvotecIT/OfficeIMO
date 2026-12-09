using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    /// <summary>
    /// A comment author as the people part records it: the name comments show, and the account Word uses for the
    /// author's picture and presence.
    /// </summary>
    public sealed class WordCommentAuthor {
        internal WordCommentAuthor(string name, string? userId, string? providerId) {
            Name = name;
            UserId = userId;
            ProviderId = providerId;
        }

        /// <summary>The author name comments show.</summary>
        public string Name { get; }

        /// <summary>The author's account, such as an email address or a directory id, or the name for a local author.</summary>
        public string? UserId { get; }

        /// <summary>The identity provider of <see cref="UserId"/>, such as <c>AD</c>, <c>Windows Live</c> or <c>None</c>.</summary>
        public string? ProviderId { get; }
    }

    public partial class WordDocument {
        private const string PeopleContentType = "application/vnd.openxmlformats-officedocument.wordprocessingml.people+xml";

        /// <summary>The comment authors recorded in the document's people part.</summary>
        public IReadOnlyList<WordCommentAuthor> CommentAuthors {
            get {
                var authors = new List<WordCommentAuthor>();
                foreach (OfficeXmlNode person in People(PeopleRoot(create: false))) {
                    OfficeXmlNode presence = person.Child(WordXml.W15, "presenceInfo");
                    authors.Add(new WordCommentAuthor(person.Attr(WordXml.W15, "author") ?? string.Empty,
                        presence.Attr(WordXml.W15, "userId"), presence.Attr(WordXml.W15, "providerId")));
                }
                return authors;
            }
        }

        /// <summary>
        /// Records the account behind a comment author, so Word shows that account's picture and presence for the
        /// author's comments. Comments added through the API record their authors as local authors automatically.
        /// </summary>
        /// <param name="name">The author name the comments show.</param>
        /// <param name="userId">The author's account, such as an email address.</param>
        /// <param name="providerId">The identity provider: <c>AD</c> for Microsoft Entra accounts, <c>Windows Live</c> for Microsoft accounts, or <c>None</c>.</param>
        public void SetCommentAuthor(string name, string userId, string providerId = "AD") {
            ArgumentException.ThrowIfNullOrWhiteSpace(name);
            ArgumentException.ThrowIfNullOrWhiteSpace(userId);
            ArgumentException.ThrowIfNullOrWhiteSpace(providerId);
            OfficeXmlNode person = EnsureCommentAuthor(name);
            OfficeXmlNode presence = person.Child(WordXml.W15, "presenceInfo");
            if (presence.IsNone) presence = person.Append(person.CreateElement(WordXml.W15, "presenceInfo", "w15"));
            WordXmlNodes.SetAttribute(presence, "w15", WordXml.W15, "providerId", providerId);
            WordXmlNodes.SetAttribute(presence, "w15", WordXml.W15, "userId", userId);
            _ownedModel?.MarkChanged();
        }

        /// <summary>The people part entry for an author, added as a local author when missing.</summary>
        internal OfficeXmlNode EnsureCommentAuthor(string? name) {
            if (string.IsNullOrEmpty(name) || IsOwnedReadOnly) return default;
            OfficeXmlNode root = PeopleRoot(create: true);
            if (root.IsNone) return default;
            foreach (OfficeXmlNode existing in People(root)) {
                if (string.Equals(existing.Attr(WordXml.W15, "author"), name, StringComparison.Ordinal)) return existing;
            }
            OfficeXmlNode person = root.Append(root.CreateElement(WordXml.W15, "person", "w15"));
            WordXmlNodes.SetAttribute(person, "w15", WordXml.W15, "author", name!);
            OfficeXmlNode presence = person.Append(person.CreateElement(WordXml.W15, "presenceInfo", "w15"));
            WordXmlNodes.SetAttribute(presence, "w15", WordXml.W15, "providerId", "None");
            WordXmlNodes.SetAttribute(presence, "w15", WordXml.W15, "userId", name!);
            _ownedModel?.MarkChanged();
            return person;
        }

        private static IEnumerable<OfficeXmlNode> People(OfficeXmlNode root) {
            for (OfficeXmlNode child = root.FirstChild; child.Exists; child = child.NextSibling) {
                if (child.NamespaceUri == WordXml.W15 && child.LocalName == "person") yield return child;
            }
        }

        private OfficeXmlNode PeopleRoot(bool create) {
            if (_ownedModel is not { } model) return default;
            string? name = WordOwnedSave.RelatedParts(model, WordPackageView.PeopleRelationshipType).FirstOrDefault();
            if (name != null) {
                OfficeXmlTree existing = model.Package.GetXml(name);
                return new OfficeXmlNode(existing, existing.Root);
            }
            if (!create) return default;
            string path = model.Package.FreePartName("/word/people", ".xml");
            int ns = model.Namespaces.GetId(WordXml.W15, out _);
            OfficeXmlTree tree = model.Package.CreateXmlPart(path, PeopleContentType, ns, "people");
            OfficeXmlNode root = new(tree, tree.Root);
            root.DeclareNamespace("w15", WordXml.W15);
            model.Package.AddRelationship(model.MainPartName, WordPackageView.PeopleRelationshipType,
                OfficeOpcPartNames.GetRelativeTarget(model.MainPartName, path), id: OfficeOpcEditablePackage.RandomRelationshipId());
            model.MarkChanged();
            return root;
        }
    }
}
