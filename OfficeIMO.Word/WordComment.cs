using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using System.Xml;

namespace OfficeIMO.Word {
    /// <summary>
    /// A wrapper for Word document comments.
    /// </summary>
    public partial class WordComment : WordElement {
        private readonly WordDocument _document;
        private OfficeXmlNode _comment;
        private OfficeXmlNode _commentEx;
        private OfficeXmlNode _commentsRoot;
        private bool _removed;

        private OfficeXmlNode CommentNode {
            get {
                if (_removed) throw new InvalidOperationException("Comment is no longer present in the document.");
                if (_commentsRoot.IsNone || _document.IsDisposed) return _comment;
                OfficeXmlNode root = GetCommentRoot(_document, extended: false, create: false);
                if (root == _commentsRoot) return _comment;

                int position = 0;
                foreach (OfficeXmlNode candidate in root.Children(W, "comment")) {
                    if (candidate.WAttr("id") == Id) {
                        _commentsRoot = root;
                        _comment = candidate;
                        OfficeXmlNode[] extensions = ReadExtensions(_document);
                        _commentEx = FindCommentExForComment(candidate, extensions, IndexCommentExByParagraphId(extensions), position);
                        return _comment;
                    }
                    position++;
                }
                throw new InvalidOperationException("Comment is no longer present in the document.");
            }
        }

        private OfficeXmlNode CommentExtensionNode {
            get {
                _ = CommentNode;
                return _commentEx;
            }
        }

        /// <summary>
        /// ID of a comment
        /// </summary>
        public string? Id { get; }

        /// <summary>
        /// Identifier used to link threaded replies.
        /// </summary>
        public string? ParaId => CommentExtensionNode.Attr(WordXml.W15, "paraId") ?? GetCommentParagraphId(CommentNode);

        /// <summary>
        /// Identifier of parent comment if this comment is a reply.
        /// </summary>
        public string? ParentParaId => CommentExtensionNode.Attr(WordXml.W15, "paraIdParent");

        /// <summary>
        /// Whether the comment is marked resolved. A null value means the document has no resolved-state metadata for this comment.
        /// </summary>
        public bool? IsResolved => WordXml.ParseOnOff(CommentExtensionNode.Attr(WordXml.W15, "done"));

        /// <summary>
        /// Parent comment instance if available.
        /// </summary>
        public WordComment? ParentComment => _document.Comments.FirstOrDefault(c => c.ParaId == ParentParaId);

        /// <summary>
        /// Replies for this comment.
        /// </summary>
        public List<WordComment> Replies => _document.Comments.Where(c => c.ParentParaId == ParaId).ToList();

        /// <summary>
        /// Paragraph and run views for converters that need to preserve rich comment content.
        /// </summary>
        internal IReadOnlyList<WordParagraph> Paragraphs => ReadParagraphs();

        /// <summary>
        /// Text content of a comment
        /// </summary>
        public string? Text {
            get {
                return string.Concat(ReadParagraphs().Select(paragraph => paragraph.Text));
            }
            set {
                List<WordParagraph> paragraphs = ReadParagraphs();
                paragraphs[paragraphs.Count > 1 ? 1 : 0].Text = value ?? string.Empty;
            }
        }

        /// <summary>
        /// Initials of a person who created a comment
        /// </summary>
        public string? Initials {
            get {
                return CommentNode.WAttr("initials");
            }
            set {
                WriteAttribute("initials", value);
            }
        }

        /// <summary>
        /// Full name of a person who created a comment
        /// </summary>
        public string? Author {
            get {
                return CommentNode.WAttr("author");
            }
            set {
                WriteAttribute("author", value);
            }
        }

        /// <summary>
        /// DateTime when the comment was created
        /// </summary>
        public DateTime? DateTime {
            get => ReadDate(CommentNode);
            set => WriteAttribute("date", value.HasValue ? XmlConvert.ToString(value.Value, XmlDateTimeSerializationMode.RoundtripKind) : null);
        }
        private void WriteAttribute(string name, string? value) {
            CommentNode.SetAttribute(W, name, value);
            _document._ownedModel?.MarkChanged();
        }
    }
}
