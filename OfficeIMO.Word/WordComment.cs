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

        /// <summary>
        /// ID of a comment
        /// </summary>
        public string? Id => _comment.WAttr("id");

        /// <summary>
        /// Identifier used to link threaded replies.
        /// </summary>
        public string? ParaId => _commentEx.Attr(WordXml.W15, "paraId") ?? GetCommentParagraphId(_comment);

        /// <summary>
        /// Identifier of parent comment if this comment is a reply.
        /// </summary>
        public string? ParentParaId => _commentEx.Attr(WordXml.W15, "paraIdParent");

        /// <summary>
        /// Whether the comment is marked resolved. A null value means the document has no resolved-state metadata for this comment.
        /// </summary>
        public bool? IsResolved => WordXml.ParseOnOff(_commentEx.Attr(WordXml.W15, "done"));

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
                return _comment.WAttr("initials");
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
                return _comment.WAttr("author");
            }
            set {
                WriteAttribute("author", value);
            }
        }

        /// <summary>
        /// DateTime when the comment was created
        /// </summary>
        public DateTime? DateTime {
            get => ReadDate(_comment);
            set => WriteAttribute("date", value.HasValue ? XmlConvert.ToString(value.Value, XmlDateTimeSerializationMode.RoundtripKind) : null);
        }
        private void WriteAttribute(string name, string? value) {
            _comment.SetAttribute(W, name, value);
            _document._ownedModel?.MarkChanged();
        }
    }
}
