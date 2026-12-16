namespace OfficeIMO.Word {
    /// <summary>
    /// Provides helper methods for mapping between heading levels and paragraph styles.
    /// </summary>
    internal static class WordHeadingStyleMapper {
        /// <summary>
        /// Returns the corresponding paragraph style for the specified heading level.
        /// </summary>
        /// <param name="level">Heading level starting at 1.</param>
        /// <returns>The matching <see cref="WordParagraphStyle"/> value.</returns>
        public static WordParagraphStyle GetHeadingStyleForLevel(int level) {
            return level switch {
                1 => WordParagraphStyle.Heading1,
                2 => WordParagraphStyle.Heading2,
                3 => WordParagraphStyle.Heading3,
                4 => WordParagraphStyle.Heading4,
                5 => WordParagraphStyle.Heading5,
                6 => WordParagraphStyle.Heading6,
                7 => WordParagraphStyle.Heading7,
                8 => WordParagraphStyle.Heading8,
                9 => WordParagraphStyle.Heading9,
                _ => WordParagraphStyle.Heading1,
            };
        }

        /// <summary>
        /// Resolves the heading level for the provided paragraph style.
        /// </summary>
        /// <param name="style">Paragraph style to evaluate.</param>
        /// <returns>The heading level or 0 when the style is not a heading.</returns>
        public static int GetLevelForHeadingStyle(WordParagraphStyle style) {
            return style switch {
                WordParagraphStyle.Heading1 => 1,
                WordParagraphStyle.Heading2 => 2,
                WordParagraphStyle.Heading3 => 3,
                WordParagraphStyle.Heading4 => 4,
                WordParagraphStyle.Heading5 => 5,
                WordParagraphStyle.Heading6 => 6,
                WordParagraphStyle.Heading7 => 7,
                WordParagraphStyle.Heading8 => 8,
                WordParagraphStyle.Heading9 => 9,
                _ => 0,
            };
        }
    }
}
