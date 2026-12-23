namespace OfficeIMO.Word.Pdf {
    /// <summary>
    /// Selects which Word's page layout <see cref="WordPdfMarkupView.AllMarkup"/> follows. Word for Windows and Word for
    /// Mac scale the page, size the markup pane and choose the comments that get a balloon differently.
    /// </summary>
    public enum WordPdfMarkupLayout {
        /// <summary>Follows Word for Mac when the export runs on macOS and Word for Windows on every other system.</summary>
        Automatic,

        /// <summary>
        /// Follows Word for Windows on any system: the pane reaches the paper edge, balloon text takes its size from the
        /// Balloon Text style, and a comment whose range crosses a table boundary has a balloon like any other.
        /// </summary>
        WordForWindows,

        /// <summary>
        /// Follows Word for Mac on any system: the page is slightly smaller, balloon labels use Times New Roman, and a
        /// comment whose range crosses a table boundary has no balloon.
        /// </summary>
        WordForMac
    }
}
