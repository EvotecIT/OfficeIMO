namespace OfficeIMO.Word {
    /// <summary>Where a caption goes relative to the item it describes.</summary>
    public enum WordCaptionPosition {
        /// <summary>The caption paragraph comes before the item.</summary>
        Above,
        /// <summary>The caption paragraph comes after the item.</summary>
        Below
    }

    /// <summary>Settings for <see cref="WordDocument.AddCaption(WordElement, WordCaptionOptions?)"/>.</summary>
    public sealed class WordCaptionOptions {
        /// <summary>
        /// Gets or sets the caption label, such as <c>Figure</c>, <c>Table</c>, <c>Equation</c> or a custom label.
        /// It is shown before the number and names the <c>SEQ</c> sequence. When it is not set, tables get
        /// <c>Table</c>, equations get <c>Equation</c> and pictures get <c>Figure</c>.
        /// </summary>
        public string? Label { get; set; }

        /// <summary>Gets or sets the caption text shown after the number.</summary>
        public string? Text { get; set; }

        /// <summary>Gets or sets the text between the number and <see cref="Text"/>. Defaults to <c>": "</c>.</summary>
        public string TextSeparator { get; set; } = ": ";

        /// <summary>
        /// Gets or sets where the caption goes. When it is not set, table captions go above the table and other
        /// captions below the item.
        /// </summary>
        public WordCaptionPosition? Position { get; set; }

        /// <summary>
        /// Gets or sets the heading level (1 to 9) whose number prefixes the caption number, as in <c>2-1</c>. The
        /// caption numbers restart after each heading of that level. The headings must be numbered. When it is not
        /// set, captions are numbered through the whole document.
        /// </summary>
        public int? ChapterHeadingLevel { get; set; }

        /// <summary>Gets or sets the text between the chapter number and the caption number. Defaults to a hyphen.</summary>
        public string ChapterSeparator { get; set; } = "-";
    }
}
