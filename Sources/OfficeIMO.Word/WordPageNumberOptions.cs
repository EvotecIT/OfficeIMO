namespace OfficeIMO.Word {
    /// <summary>Settings for <c>AddPageNumber</c> on headers, footers and paragraphs.</summary>
    public sealed class WordPageNumberOptions {
        /// <summary>
        /// Gets or sets a page-number gallery style to insert in a header or footer. When set, the other settings are
        /// ignored and the styled block is added as Word's gallery does. Not available on a paragraph.
        /// </summary>
        public WordPageNumberStyle? Style { get; set; }

        /// <summary>Gets or sets whether the total page count follows the page number.</summary>
        public bool IncludeTotalPages { get; set; }

        /// <summary>Gets or sets the number format of the page and page-count fields.</summary>
        public WordFieldFormat? Format { get; set; }

        /// <summary>Gets or sets the text between the page number and the total page count.</summary>
        public string Separator { get; set; } = " of ";
    }
}
