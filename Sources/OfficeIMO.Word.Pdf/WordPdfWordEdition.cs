namespace OfficeIMO.Word.Pdf {
    /// <summary>
    /// Selects which Word's PDF pages an export follows where the two differ. Word for Windows places text and
    /// lines on a 1/600 inch grid and Word for Mac on a 1/300 inch one, and the two scale the page, size the markup pane and choose the comments that get a balloon differently.
    /// </summary>
    public enum WordPdfWordEdition {
        /// <summary>Follows Word for Mac when the export runs on macOS and Word for Windows on every other system.</summary>
        Automatic,

        /// <summary>
        /// Follows Word for Windows on any system: font sizes and glyph positions are whole steps of 1/600 inch (11 point
        /// text is painted at 11.04), the markup pane reaches the paper edge, balloon text takes its size from the Balloon
        /// Text style, and a comment whose range crosses a table boundary has a balloon like any other.
        /// </summary>
        WordForWindows,

        /// <summary>
        /// Follows Word for Mac on any system: font sizes, baselines and lines are whole steps of 1/300 inch while
        /// letters keep their natural spacing, the page beside a markup pane is
        /// slightly smaller, balloon labels use Times New Roman, and a comment whose range crosses a table boundary has no
        /// balloon.
        /// </summary>
        WordForMac
    }
}
