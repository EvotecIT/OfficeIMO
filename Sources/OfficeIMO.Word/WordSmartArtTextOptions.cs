namespace OfficeIMO.Word {
    /// <summary>Formatting applied to SmartArt node text by <see cref="WordSmartArt.SetNodeText"/> and <see cref="WordSmartArt.ReplaceTexts"/>.</summary>
    public sealed class WordSmartArtTextOptions {
        /// <summary>Gets or sets a value indicating whether the text is bold.</summary>
        public bool Bold { get; set; }

        /// <summary>Gets or sets a value indicating whether the text is italic.</summary>
        public bool Italic { get; set; }

        /// <summary>Gets or sets a value indicating whether the text is underlined.</summary>
        public bool Underline { get; set; }

        /// <summary>Gets or sets the text colour, or <c>null</c> to keep the existing colour.</summary>
        public OfficeColor? Color { get; set; }

        /// <summary>Gets or sets the font size, or <c>null</c> to inherit the diagram font size.</summary>
        public OfficeLength? FontSize { get; set; }
    }
}
