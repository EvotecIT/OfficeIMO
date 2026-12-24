using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using System.Xml;

namespace OfficeIMO.Word {
    /// <summary>
    /// A wrapper for Word document comments.
    /// </summary>
    public sealed partial class WordComment : WordElement {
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
                OfficeXmlNode current = _document.ReadRetainedNode(_comment);
                if (current.IsNone || root.IsNone || current.Parent != root)
                    throw new InvalidOperationException("Comment is no longer present in the document.");
                if (root != _commentsRoot) {
                    _commentsRoot = root;
                    _comment = current;
                    FindCommentEx();
                }
                return current;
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
        public IReadOnlyList<WordComment> Replies => _document.Comments.Where(c => c.ParentParaId == ParaId).ToList();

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
                if (paragraphs.Count == 0) throw new InvalidOperationException("The comment has no paragraph to hold the text.");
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
                _document.EnsureCommentAuthor(value);
            }
        }

        /// <summary>
        /// Date and time when the comment was created. The file stores the value in UTC.
        /// </summary>
        public DateTimeOffset? Created {
            get => ReadDate(CommentNode);
            set => WriteAttribute("date", value.HasValue ? OfficeIMO.Core.Internal.OfficeTimestamp.Format(value.Value) : null);
        }
        private void WriteAttribute(string name, string? value) {
            CommentNode.SetAttribute(W, name, value);
            _document._ownedModel?.MarkChanged();
        }
    }
}
