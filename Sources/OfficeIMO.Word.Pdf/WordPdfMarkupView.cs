namespace OfficeIMO.Word.Pdf {
    /// <summary>
    /// Selects how review markup, tracked changes and comments, appears in PDF output.
    /// </summary>
    public enum WordPdfMarkupView {
        /// <summary>
        /// Matches Word's own PDF export of All Markup: insertions are underlined and deletions struck through in an
        /// author colour with change bars in the margin, and a document with comments shows each page scaled
        /// beside a markup pane of comment balloons connected to the commented text.
        /// </summary>
        AllMarkup,

        /// <summary>Shows tracked changes inline at full page size without the markup pane; comments are not drawn.</summary>
        Inline,

        /// <summary>Shows the document as if every tracked change were accepted, without comments: insertions are current text and deletions are omitted.</summary>
        Final
    }
}
