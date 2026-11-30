using System.Globalization;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word;

/// <summary>
/// Next comment and comment paragraph identifiers for one document. It is built by one pass over the comments
/// and stays valid while both comment roots are the same elements and still end with the last comment added
/// through it; any other append, removal of the last comment or replaced part makes the next comment rescan.
/// </summary>
internal sealed class WordCommentIdentityState {
    private readonly OfficeXmlNode _comments;
    private readonly OfficeXmlNode _commentsEx;
    private OfficeXmlNode _lastComment;
    private OfficeXmlNode _lastCommentEx;
    private int _lastId;
    private uint _lastParagraphId;

    private WordCommentIdentityState(OfficeXmlNode comments, OfficeXmlNode commentsEx) {
        _comments = comments;
        _commentsEx = commentsEx;
    }

    /// <summary>Returns the current state, normalizing legacy comment identities and rescanning when it is stale.</summary>
    internal static WordCommentIdentityState Get(WordDocument document, OfficeXmlNode comments, OfficeXmlNode commentsEx) {
        WordCommentIdentityState? state = document.CommentIdentities;
        if (state != null && !document._openXmlDocumentAccessed && state.IsCurrent(comments, commentsEx)) return state;

        WordCommentIdentityPlan plan = WordCommentIdentityPlan.Prepare(comments, commentsEx);
        plan.Apply(commentsEx);
        state = new WordCommentIdentityState(comments, commentsEx) { _lastParagraphId = plan.LastParagraphIdentifier };
        foreach (OfficeXmlNode comment in comments.WElements("comment")) {
            if (int.TryParse(comment.WAttr("id"), NumberStyles.Integer, CultureInfo.InvariantCulture, out int id) && id > state._lastId) {
                state._lastId = id;
            }
        }
        state.Record();
        document.CommentIdentities = state;
        return state;
    }

    internal string NextId() {
        if (_lastId == int.MaxValue) throw new InvalidOperationException("The comment identifier range is exhausted.");
        return (++_lastId).ToString(CultureInfo.InvariantCulture);
    }

    internal string NextParagraphId() {
        if (_lastParagraphId == uint.MaxValue) throw new InvalidOperationException("The comment paragraph identity range is exhausted.");
        return (++_lastParagraphId).ToString("X8", CultureInfo.InvariantCulture);
    }

    /// <summary>Takes in a comment just appended through this state, including paragraph ids it carried in.</summary>
    internal void Added(OfficeXmlNode comment) {
        foreach (OfficeXmlNode paragraph in comment.WElements("p")) {
            if (uint.TryParse(paragraph.Attr(WordXml.W14, "paraId"), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out uint value) &&
                value > _lastParagraphId) {
                _lastParagraphId = value;
            }
        }
        Record();
    }

    private bool IsCurrent(OfficeXmlNode comments, OfficeXmlNode commentsEx) =>
        comments == _comments && commentsEx == _commentsEx &&
        LastContent(comments) == _lastComment && LastContent(commentsEx) == _lastCommentEx;

    private void Record() {
        _lastComment = LastContent(_comments);
        _lastCommentEx = LastContent(_commentsEx);
    }
    private static OfficeXmlNode LastContent(OfficeXmlNode root) {
        OfficeXmlNode last = root.LastChild;
        return last.LocalName == "extLst" ? last.PreviousSibling : last;
    }
}
