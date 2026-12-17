namespace OfficeIMO.Word {
    /// <summary>Settings for <see cref="WordTableOfContents.RefreshCaptionList(WordCaptionListRefreshOptions?)"/>.</summary>
    [PowerForge.Fluent.Fluent]
    public sealed class WordCaptionListRefreshOptions {
        /// <summary>
        /// Gets or sets the caption sequence to list, for example <c>Figure</c> or <c>Table</c>.
        /// <c>null</c> uses the sequence named by the list's <c>TOC \c</c> switch, or <c>Figure</c> when the field has none.
        /// </summary>
        public string? SequenceIdentifier { get; set; }

        /// <summary>Gets or sets the title shown above the generated list. Defaults to <c>List of</c> followed by the plural sequence name.</summary>
        public string? Title { get; set; }
    }
}
