namespace OfficeIMO.Word {
    // Convenience helpers for working with section-scoped headers/footers.
    public partial class WordSection {
        /// <summary>
        /// Adds a paragraph to the section header of the requested type.
        /// </summary>
#pragma warning disable RS0026 // Overloads differ by required parameters; optional ones stay last.
        public WordParagraph AddHeaderParagraph(string text, OfficeHeaderFooterKind type, bool removeExistingParagraphs = false) {
#pragma warning restore RS0026
            var header = PageSetup.GetHeader(type) ?? throw new InvalidOperationException("Header not available for this section.");
            if (removeExistingParagraphs) {
                // Clear existing header paragraphs
                foreach (var p in header.Paragraphs.ToList()) p.Remove();
            }
            return string.IsNullOrEmpty(text) ? header.AddParagraph("") : header.AddParagraph(text);
        }
        /// <summary>
        /// Adds a paragraph to the default section header.
        /// </summary>
        /// <param name="text">Paragraph text.</param>
        /// <param name="removeExistingParagraphs">True to clear existing paragraphs.</param>
        public WordParagraph AddHeaderParagraph(string text = "", bool removeExistingParagraphs = false) =>
            AddHeaderParagraph(text, OfficeHeaderFooterKind.Default, removeExistingParagraphs);

        /// <summary>
        /// Adds a paragraph to the section footer of the requested type.
        /// </summary>
#pragma warning disable RS0026 // Overloads differ by required parameters; optional ones stay last.
        public WordParagraph AddFooterParagraph(string text, OfficeHeaderFooterKind type, bool removeExistingParagraphs = false) {
#pragma warning restore RS0026
            var footer = PageSetup.GetFooter(type) ?? throw new InvalidOperationException("Footer not available for this section.");
            if (removeExistingParagraphs) {
                foreach (var p in footer.Paragraphs.ToList()) p.Remove();
            }
            return string.IsNullOrEmpty(text) ? footer.AddParagraph("") : footer.AddParagraph(text);
        }
        /// <summary>
        /// Adds a paragraph to the default section footer.
        /// </summary>
        /// <param name="text">Paragraph text.</param>
        /// <param name="removeExistingParagraphs">True to clear existing paragraphs.</param>
        public WordParagraph AddFooterParagraph(string text = "", bool removeExistingParagraphs = false) =>
            AddFooterParagraph(text, OfficeHeaderFooterKind.Default, removeExistingParagraphs);
    }
}
