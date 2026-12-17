namespace OfficeIMO.Word {
    /// <summary>Settings for <see cref="WordTableOfContents.RefreshIndex(WordIndexRefreshOptions?)"/>.</summary>
    [PowerForge.Fluent.Fluent]
    public sealed class WordIndexRefreshOptions {
        /// <summary>Gets or sets the title shown above the generated index. Defaults to <c>Index</c>.</summary>
        public string? Title { get; set; }

        /// <summary>Gets or sets the Word index entry type from <c>XE \f</c> switches; <c>null</c> includes every entry type.</summary>
        public string? EntryType { get; set; }

        /// <summary>Gets or sets the bookmark from an <c>INDEX \b</c> switch that limits the scanned body; <c>null</c> scans the whole body.</summary>
        public string? BookmarkName { get; set; }
    }
}
