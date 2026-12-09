using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word;

public partial class WordComment {
    internal static WordComment CreateDetached(WordDocument document, WordCellComment definition,
        string identifier, string paragraphIdentifier) {
        OfficeXmlNode comment = OfficeXmlNode.None.CreateElement(W, "comment");
        comment.SetAttribute(W, "id", identifier);
        comment.SetAttribute(W, "author", definition.Author);
        comment.SetAttribute(W, "initials", definition.Initials);
        if (definition.DateTime.HasValue)
            comment.SetAttribute(W, "date", System.Xml.XmlConvert.ToString(definition.DateTime.Value, System.Xml.XmlDateTimeSerializationMode.RoundtripKind));
        OfficeXmlNode paragraph = AddWordChild(comment, "p");
        SetParagraphId(paragraph, paragraphIdentifier);
        OfficeXmlNode run = AddWordChild(paragraph, "r");
        WordOwnedText.Write(run.Tree!, run.Node, definition.Text);
        OfficeXmlNode extension = OfficeXmlNode.None.CreateElement(WordXml.W15, "commentEx", "w15");
        SetMetadata(extension, "paraId", paragraphIdentifier);
        return new WordComment(document, comment, extension);
    }

    internal void AppendTo(OfficeXmlNode comments, OfficeXmlNode commentsEx) {
        _comment = _document.TrackRetainedNode(WordParagraph.InsertBeforeTerminalExtension(comments, _comment));
        _commentsRoot = comments;
        _commentEx = WordParagraph.InsertBeforeTerminalExtension(commentsEx, _commentEx);
        _document.EnsureCommentAuthor(_comment.WAttr("author"));
    }
}
