using System.Xml;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Word {
    public partial class WordParagraph {
        /// <summary>Inserts revision text marked as added.</summary>
        /// <param name="text">Text to insert.</param>
        /// <param name="author">Revision author.</param>
        /// <param name="date">Revision date. Uses current date when null.</param>
        /// <returns>The current paragraph.</returns>
        public WordParagraph AddInsertedText(string text, string author, DateTimeOffset? date = null) =>
            AppendTrackedText(text, author, date, "ins", "rsidR", "t");

        /// <summary>Inserts revision text marked as deleted.</summary>
        /// <param name="text">Text to delete.</param>
        /// <param name="author">Revision author.</param>
        /// <param name="date">Revision date. Uses current date when null.</param>
        /// <returns>The current paragraph.</returns>
        public WordParagraph AddDeletedText(string text, string author, DateTimeOffset? date = null) =>
            AppendTrackedText(text, author, date, "del", "rsidDel", "delText");

        private WordParagraph AppendTrackedText(string text, string author, DateTimeOffset? date, string kind,
            string revisionAttribute, string textElementName) {
            EnsureInlineRun();
            OfficeXmlNode paragraph = EditParagraphForField();
            OfficeXmlNode revision = paragraph.CreateElement(W, kind);
            revision.SetAttribute(W, "author", author);
            revision.SetAttribute(W, "date", OfficeIMO.Core.Internal.OfficeTimestamp.Format(date ?? DateTimeOffset.UtcNow));
            revision.SetAttribute(W, "id", WordHeadersAndFooters.GenerateRevisionId());
            OfficeXmlNode run = revision.CreateElement(W, "r");
            run.SetAttribute(W, revisionAttribute, WordHeadersAndFooters.GenerateRsid());
            OfficeXmlNode content = run.CreateElement(W, textElementName);
            content.SetAttribute(OfficeXmlNamespaces.Xml, "space", "preserve");
            content.SetInnerText(text);
            run.Append(content);
            revision.Append(run);
            MarkInlineEdit(InsertBeforeTerminalExtension(paragraph, revision));
            return this;
        }
    }
}
