namespace OfficeIMO.Word {
    /// <summary>
    /// Optional settings for a hyperlink or bookmark link added with <c>AddHyperlink</c> or <c>AddBookmarkLink</c>.
    /// </summary>
    public sealed class WordHyperlinkOptions {
        /// <summary>
        /// Gets or sets a value indicating whether the link text gets the built-in Hyperlink character style.
        /// </summary>
        public bool ApplyStyle { get; set; }

        /// <summary>
        /// Gets or sets the tooltip Word shows when the pointer rests on the link.
        /// </summary>
        public string? Tooltip { get; set; }

        /// <summary>
        /// Gets or sets a value indicating whether Word records the link in its list of followed links. Defaults to <c>true</c>.
        /// </summary>
        public bool History { get; set; } = true;
    }
}
