using System.Globalization;

namespace OfficeIMO.Word.Html {
    internal static class HtmlWordRoundTripMarkers {
        private const string MarkerNamespace = "_OfficeIMO7D728D6B_";
        private const string FigureBeforePrefix = MarkerNamespace + "FB_";
        private const string FigureAfterPrefix = MarkerNamespace + "FA_";

        // The span holding a numbered heading's number, which Word draws from the heading's numbering.
        internal const string HeadingNumberClass = "heading-number";

        // A Word tab character, and the box that ends at the tab stop it goes to.
        internal const string TabClass = "officeimo-tab";
        internal const string TabStopClass = "officeimo-tab-stop";
        // The new line a positional tab behind the line's end starts.
        internal const string TabLineClass = "officeimo-tab-line";
        internal const string TabAlignmentAttribute = "data-word-tab-alignment";
        internal const string TabPositionAttribute = "data-word-tab-position";
        internal const string TabLeaderAttribute = "data-word-tab-leader";
        // A page break inside a paragraph.
        internal const string PageBreakClass = "word-page-break";
        // A section's page borders, drawn over its page box, and where they are measured from.
        internal const string PageBorderClass = "word-page-border";
        internal const string PageBorderOffsetAttribute = "data-word-page-border-offset";
        internal const string PageBorderSpaceAttribute = "data-word-page-border-space";
        // A run a Word comment covers; data-word-comment-id names the comments.
        internal const string CommentRangeClass = "word-comment";

        // The link from a footnote or endnote back to its reference.
        internal const string NoteBackLinkClass = "word-note-backref";
        // The Word name of a bookmark whose id was renamed because the page already used its name.
        internal const string BookmarkNameAttribute = "data-word-bookmark";

        internal const string ListItemTableTag = "OfficeIMO:7D728D6B:Html:ListItemTable:v1";

        /// <summary>
        /// Class of the box that holds consecutive Word paragraphs sharing one border, which Word
        /// draws as a single box. Every paragraph in it carries the whole border.
        /// </summary>
        internal const string ParagraphBorderGroupClass = "word-border-group";

        internal static string CreateFigureCaptionBookmark(bool before, int sequence) =>
            (before ? FigureBeforePrefix : FigureAfterPrefix) +
            sequence.ToString("D8", CultureInfo.InvariantCulture);

        internal static bool IsFigureCaptionBookmark(string? name, bool before) {
            string prefix = before ? FigureBeforePrefix : FigureAfterPrefix;
            if (name == null || name.Length != prefix.Length + 8 ||
                !name.StartsWith(prefix, StringComparison.Ordinal)) {
                return false;
            }

            for (int index = prefix.Length; index < name.Length; index++) {
                if (name[index] < '0' || name[index] > '9') return false;
            }
            return true;
        }
    }
}
