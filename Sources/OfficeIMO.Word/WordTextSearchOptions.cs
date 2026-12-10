namespace OfficeIMO.Word {
    /// <summary>
    /// Comparison settings and hyperlink scope for <see cref="WordDocument.ReplaceAll(string, string, OfficeTextSearchOptions?)"/>.
    /// </summary>
    /// <remarks>
    /// Matching follows <see cref="OfficeTextSearchOptions"/>: ordinal and case-insensitive unless
    /// <see cref="OfficeTextSearchOptions.MatchCase"/> is set. Hyperlink display text is document text and is always searched.
    /// </remarks>
    [PowerForge.Fluent.Fluent]
    public sealed class WordTextSearchOptions : OfficeTextSearchOptions {
        /// <summary>Also replaces text in external hyperlink addresses. A replacement that does not form a valid URI is skipped. The default is <c>false</c>.</summary>
        public bool IncludeHyperlinkAddresses { get; set; }

        /// <summary>Also replaces text in internal hyperlink anchors and in bookmark names, so renamed targets stay linked. The default is <c>false</c>.</summary>
        public bool IncludeHyperlinkAnchors { get; set; }

        /// <summary>Also replaces text in hyperlink screen tips. The default is <c>false</c>.</summary>
        public bool IncludeHyperlinkTooltips { get; set; }
    }
}
