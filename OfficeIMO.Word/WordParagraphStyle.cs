namespace OfficeIMO.Word {
    /// <summary>
    /// Lists built-in and custom paragraph styles.
    /// </summary>
    public enum WordParagraphStyles {
        /// <summary>
        /// The default paragraph style.
        /// </summary>
        Normal,
        /// <summary>
        /// First-level heading.
        /// </summary>
        Heading1,
        /// <summary>
        /// Second-level heading.
        /// </summary>
        Heading2,
        /// <summary>
        /// Third-level heading.
        /// </summary>
        Heading3,
        /// <summary>
        /// Fourth-level heading.
        /// </summary>
        Heading4,
        /// <summary>
        /// Fifth-level heading.
        /// </summary>
        Heading5,
        /// <summary>
        /// Sixth-level heading.
        /// </summary>
        Heading6,
        /// <summary>
        /// Seventh-level heading.
        /// </summary>
        Heading7,
        /// <summary>
        /// Eighth-level heading.
        /// </summary>
        Heading8,
        /// <summary>
        /// Ninth-level heading.
        /// </summary>
        Heading9,
        /// <summary>
        /// Style used for list paragraphs.
        /// </summary>
        ListParagraph,
        /// <summary>
        /// Placeholder for a custom paragraph style.
        /// </summary>
        Custom,
        /// <summary>The document title style.</summary>
        Title,
        /// <summary>The document subtitle style.</summary>
        Subtitle
    }

    /// <summary>
    /// Converts between <see cref="WordParagraphStyles"/> values and the style identifiers stored in documents.
    /// Use <see cref="WordDocument.Styles"/> to create, inspect and change a document's styles.
    /// </summary>
    public static class WordParagraphStyle {
        /// <summary>
        /// Converts an enumeration value to its style name string.
        /// </summary>
        public static string ToStringStyle(this WordParagraphStyles style) {
            switch (style) {
                case WordParagraphStyles.Normal: return "Normal";
                case WordParagraphStyles.Heading1: return "Heading1";
                case WordParagraphStyles.Heading2: return "Heading2";
                case WordParagraphStyles.Heading3: return "Heading3";
                case WordParagraphStyles.Heading4: return "Heading4";
                case WordParagraphStyles.Heading5: return "Heading5";
                case WordParagraphStyles.Heading6: return "Heading6";
                case WordParagraphStyles.Heading7: return "Heading7";
                case WordParagraphStyles.Heading8: return "Heading8";
                case WordParagraphStyles.Heading9: return "Heading9";
                case WordParagraphStyles.ListParagraph: return "ListParagraph";
                case WordParagraphStyles.Title: return "Title";
                case WordParagraphStyles.Subtitle: return "Subtitle";
                case WordParagraphStyles.Custom: return "Custom";
            }

            throw new ArgumentOutOfRangeException(nameof(style));
        }

        /// <summary>
        /// Converts a style name string to its enumeration value.
        /// </summary>
        public static WordParagraphStyles GetStyle(string? style) {
            return style switch {
                "Normal" => WordParagraphStyles.Normal,
                "Heading1" => WordParagraphStyles.Heading1,
                "Heading2" => WordParagraphStyles.Heading2,
                "Heading3" => WordParagraphStyles.Heading3,
                "Heading4" => WordParagraphStyles.Heading4,
                "Heading5" => WordParagraphStyles.Heading5,
                "Heading6" => WordParagraphStyles.Heading6,
                "Heading7" => WordParagraphStyles.Heading7,
                "Heading8" => WordParagraphStyles.Heading8,
                "Heading9" => WordParagraphStyles.Heading9,
                "ListParagraph" => WordParagraphStyles.ListParagraph,
                "Title" => WordParagraphStyles.Title,
                "Subtitle" => WordParagraphStyles.Subtitle,
                _ => WordParagraphStyles.Custom,
            };
        }
        /// <summary>
        /// This method is used to simplify creating TOC List with Headings
        /// </summary>
        /// <param name="level"></param>
        /// <returns></returns>
        /// <exception cref="ArgumentOutOfRangeException"></exception>
        internal static WordParagraphStyles GetStyle(int level) {
            switch (level) {
                case 0: return WordParagraphStyles.Heading1;
                case 1: return WordParagraphStyles.Heading2;
                case 2: return WordParagraphStyles.Heading3;
                case 3: return WordParagraphStyles.Heading4;
                case 4: return WordParagraphStyles.Heading5;
                case 5: return WordParagraphStyles.Heading6;
                case 6: return WordParagraphStyles.Heading7;
                case 7: return WordParagraphStyles.Heading8;
                case 8: return WordParagraphStyles.Heading9;
            }
            throw new ArgumentOutOfRangeException("Level too high or too low: " + level + ". Only between 0 and 8 is possible.");
        }
    }
}
