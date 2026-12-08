using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    // A wrapper for Word document comments.
    public partial class WordComment {
        private const int W = OfficeXmlNamespaces.WordprocessingML;

        private WordComment(WordDocument document, OfficeXmlNode comment, OfficeXmlNode extension) {
            _document = document;
            Id = comment.WAttr("id");
            _commentsRoot = comment.Parent;
            _comment = _commentsRoot.IsNone ? comment : document.TrackRetainedNode(comment);
            _commentEx = extension;
        }

        private List<WordParagraph> ReadParagraphs() {
            OfficeXmlNode comment = CommentNode;
            if (comment.Tree is { } tree) {
                List<WordParagraph> owned = WordOwnedParagraphs.CollectStory(_document, tree, comment.Node);
                if (owned.Count > 0) return owned;
            }

            var paragraphs = new List<WordParagraph>();
            foreach (OfficeXmlNode node in comment.Children(W, "p")) {
                WordParagraph paragraph = WordParagraph.Wrap(_document, node);
                List<WordParagraph> runs = paragraph.GetRuns().ToList();
                if (runs.Count > 0) paragraphs.AddRange(runs);
                else paragraphs.Add(paragraph);
            }
            if (paragraphs.Count == 0) throw new InvalidOperationException("A comment must contain at least one paragraph.");
            return paragraphs;
        }

        internal static OfficeXmlNode GetCommentRoot(WordDocument document, bool extended, bool create) {
            string type = extended ? WordPackageView.CommentsExtendedRelationshipType : WordPackageView.CommentsRelationshipType;
            WordPartView? part = WordPackageView.For(document).Main?.FirstPart(type);
            if (part != null) {
                OfficeXmlNode root = part.Root;
                if (!root.IsNone) {
                    if (!extended && root.Tree is { } owned) document.RegisterRunningStory(part.PartName, owned);
                    return root;
                }
            }
            if (!create) return default;

            WordPackageModel model = document.Model;

            string name = extended ? "commentsExtended" : "comments";
            string path = model.Package.FreePartName("/word/" + name, ".xml");

            int ns = extended ? model.Namespaces.GetId(WordXml.W15, out _) : W;
            OfficeXmlTree tree = model.Package.CreateXmlPart(path,
                WordPackageView.WordprocessingMlContentType(name),
                ns, extended ? "commentsEx" : "comments");
            OfficeXmlNode created = new OfficeXmlNode(tree, tree.Root);
            if (extended) {
                created.DeclareNamespace("w15", WordXml.W15);
            } else {
                created.DeclareNamespace("mc", OfficeXmlNamespaces.KnownUri(OfficeXmlNamespaces.MarkupCompatibility)!);
                created.DeclareNamespace("w14", WordXml.W14);
                created.SetAttribute(OfficeXmlNamespaces.MarkupCompatibility, "Ignorable", "w14");
                document.RegisterRunningStory(path, tree);
            }
            model.Package.AddRelationship(model.MainPartName, type, path, id: OfficeOpcEditablePackage.RandomRelationshipId());
            model.MarkChanged();
            return created;
        }

        private static OfficeXmlNode AddWordChild(OfficeXmlNode parent, string name) =>
            WordParagraph.InsertBeforeTerminalExtension(parent, parent.CreateElement(W, name));

        internal static OfficeXmlNode AppendCommentExtension(OfficeXmlNode parent) =>
            WordParagraph.InsertBeforeTerminalExtension(parent, parent.CreateElement(WordXml.W15, "commentEx", "w15"));

        internal static void SetMetadata(OfficeXmlNode extension, string attribute, string value) =>
            WordXmlNodes.SetAttribute(extension, "w15", WordXml.W15, attribute, value);

        internal static void SetParagraphId(OfficeXmlNode paragraph, string value) =>
            WordXmlNodes.SetAttribute(paragraph, "w14", WordXml.W14, "paraId", value);

        internal static DateTime? ReadDate(OfficeXmlNode comment) {
            string? token = comment.WAttr("date");
            return token == null ? null : System.Xml.XmlConvert.ToDateTime(token, System.Xml.XmlDateTimeSerializationMode.RoundtripKind);
        }

        internal static Dictionary<string, OfficeXmlNode> IndexCommentExByParagraphId(IEnumerable<OfficeXmlNode> extensions) {
            var indexed = new Dictionary<string, OfficeXmlNode>(StringComparer.Ordinal);
            foreach (OfficeXmlNode extension in extensions) {
                string? id = extension.Attr(WordXml.W15, "paraId");
                if (!string.IsNullOrWhiteSpace(id) && !indexed.ContainsKey(id!)) indexed.Add(id!, extension);
            }
            return indexed;
        }

        internal static OfficeXmlNode FindCommentExForComment(OfficeXmlNode comment,
            IReadOnlyList<OfficeXmlNode> extensions, IReadOnlyDictionary<string, OfficeXmlNode> indexed, int position) {
            string? id = GetCommentParagraphId(comment);
            return id != null
                ? indexed.TryGetValue(id, out OfficeXmlNode extension) ? extension : default
                : position >= 0 && position < extensions.Count ? extensions[position] : default;
        }

        // Word keys comment metadata by the paragraph id of the comment's last paragraph.
        internal static string? GetCommentParagraphId(OfficeXmlNode comment) {
            string? last = null;
            foreach (OfficeXmlNode paragraph in comment.Children(W, "p")) {
                string? id = paragraph.Attr(WordXml.W14, "paraId");
                if (!string.IsNullOrWhiteSpace(id)) last = id;
            }
            return last;
        }

        internal static OfficeXmlNode GetCommentIdentityParagraph(OfficeXmlNode comment) {
            OfficeXmlNode last = default;
            foreach (OfficeXmlNode paragraph in comment.Children(W, "p")) last = paragraph;
            return last;
        }

        private static string EnsureCommentParaId(WordComment comment, WordCommentIdentityState identities, OfficeXmlNode commentsEx) {
            string? id = comment.ParaId;
            if (string.IsNullOrWhiteSpace(id)) {
                id = identities.NextParagraphId();
                SetParagraphId(GetCommentIdentityParagraph(comment.CommentNode), id);
            }

            OfficeXmlNode extension = comment.FindCommentEx();
            if (extension.IsNone || extension.Parent.IsNone) extension = AppendCommentExtension(commentsEx);
            if (!string.Equals(extension.Attr(WordXml.W15, "paraId"), id, StringComparison.Ordinal))
                SetMetadata(extension, "paraId", id!);
            comment._commentEx = extension;
            return id!;
        }

    }
}
