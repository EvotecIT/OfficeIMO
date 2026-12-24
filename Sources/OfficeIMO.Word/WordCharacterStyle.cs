namespace OfficeIMO.Word {
    /// <summary>
    /// Predefined character styles available in Word documents.
    /// </summary>
    public enum WordCharacterStyle {
        /// <summary>
        /// Default character formatting used for paragraphs.
        /// </summary>
        DefaultParagraphFont,
        /// <summary>
        /// Character style associated with Heading 1 paragraphs.
        /// </summary>
        Heading1Char,
        /// <summary>
        /// Character style associated with Heading 2 paragraphs.
        /// </summary>
        Heading2Char,
        /// <summary>
        /// Character style associated with Heading 3 paragraphs.
        /// </summary>
        Heading3Char,
        /// <summary>
        /// Character style associated with Heading 4 paragraphs.
        /// </summary>
        Heading4Char,
        /// <summary>
        /// Character style associated with Heading 5 paragraphs.
        /// </summary>
        Heading5Char,
        /// <summary>
        /// Character style associated with Heading 6 paragraphs.
        /// </summary>
        Heading6Char,
        /// <summary>
        /// Character style associated with Heading 7 paragraphs.
        /// </summary>
        Heading7Char,
        /// <summary>
        /// Character style associated with Heading 8 paragraphs.
        /// </summary>
        Heading8Char,
        /// <summary>
        /// Character style associated with Heading 9 paragraphs.
        /// </summary>
        Heading9Char,
    }

    /// <summary>
    /// Helper methods for working with <see cref="WordCharacterStyle"/> values.
    /// </summary>
    internal static class WordCharacterStyleIds {
        /// <summary>
        /// Converts the style enumeration to its XML string representation.
        /// </summary>
        /// <param name="style">Style to convert.</param>
        /// <returns>String identifier used in the document.</returns>
        public static string ToStringStyle(this WordCharacterStyle style) {
            switch (style) {
                case WordCharacterStyle.DefaultParagraphFont: return "DefaultParagraphFont";
                case WordCharacterStyle.Heading1Char: return "Heading1Char";
                case WordCharacterStyle.Heading2Char: return "Heading2Char";
                case WordCharacterStyle.Heading3Char: return "Heading3Char";
                case WordCharacterStyle.Heading4Char: return "Heading4Char";
                case WordCharacterStyle.Heading5Char: return "Heading5Char";
                case WordCharacterStyle.Heading6Char: return "Heading6Char";
                case WordCharacterStyle.Heading7Char: return "Heading7Char";
                case WordCharacterStyle.Heading8Char: return "Heading8Char";
                case WordCharacterStyle.Heading9Char: return "Heading9Char";
            }

            throw new ArgumentOutOfRangeException(nameof(style));
        }

        /// <summary>
        /// Converts the XML string identifier to its corresponding <see cref="WordCharacterStyle"/> value.
        /// </summary>
        /// <param name="style">String identifier.</param>
        /// <returns>The matching enumeration value, or null for a style outside the enumeration, such as Hyperlink or a custom style.</returns>
        public static WordCharacterStyle? GetStyle(string style) {
            switch (style) {
                case "DefaultParagraphFont": return WordCharacterStyle.DefaultParagraphFont;
                case "Heading1Char": return WordCharacterStyle.Heading1Char;
                case "Heading2Char": return WordCharacterStyle.Heading2Char;
                case "Heading3Char": return WordCharacterStyle.Heading3Char;
                case "Heading4Char": return WordCharacterStyle.Heading4Char;
                case "Heading5Char": return WordCharacterStyle.Heading5Char;
                case "Heading6Char": return WordCharacterStyle.Heading6Char;
                case "Heading7Char": return WordCharacterStyle.Heading7Char;
                case "Heading8Char": return WordCharacterStyle.Heading8Char;
                case "Heading9Char": return WordCharacterStyle.Heading9Char;
            }
            return null;
        }

    }
}
