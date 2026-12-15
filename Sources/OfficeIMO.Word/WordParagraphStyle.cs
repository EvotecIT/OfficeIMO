namespace OfficeIMO.Word {
    /// <summary>
    /// Lists built-in and custom paragraph styles.
    /// </summary>
    public enum WordParagraphStyle {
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
    /// Converts between <see cref="WordParagraphStyle"/> values and the style identifiers stored in documents.
    /// Use <see cref="WordDocument.Styles"/> to create, inspect and change a document's styles.
    /// </summary>
    internal static class WordParagraphStyleIds {
        /// <summary>
        /// Converts an enumeration value to its style name string.
        /// </summary>
        public static string ToStringStyle(this WordParagraphStyle style) {
            switch (style) {
                case WordParagraphStyle.Normal: return "Normal";
                case WordParagraphStyle.Heading1: return "Heading1";
                case WordParagraphStyle.Heading2: return "Heading2";
                case WordParagraphStyle.Heading3: return "Heading3";
                case WordParagraphStyle.Heading4: return "Heading4";
                case WordParagraphStyle.Heading5: return "Heading5";
                case WordParagraphStyle.Heading6: return "Heading6";
                case WordParagraphStyle.Heading7: return "Heading7";
                case WordParagraphStyle.Heading8: return "Heading8";
                case WordParagraphStyle.Heading9: return "Heading9";
                case WordParagraphStyle.ListParagraph: return "ListParagraph";
                case WordParagraphStyle.Title: return "Title";
                case WordParagraphStyle.Subtitle: return "Subtitle";
                case WordParagraphStyle.Custom: return "Custom";
            }

            throw new ArgumentOutOfRangeException(nameof(style));
        }

        /// <summary>
        /// Converts a style name string to its enumeration value.
        /// </summary>
        public static WordParagraphStyle GetStyle(string? style) {
            return style switch {
                "Normal" => WordParagraphStyle.Normal,
                "Heading1" => WordParagraphStyle.Heading1,
                "Heading2" => WordParagraphStyle.Heading2,
                "Heading3" => WordParagraphStyle.Heading3,
                "Heading4" => WordParagraphStyle.Heading4,
                "Heading5" => WordParagraphStyle.Heading5,
                "Heading6" => WordParagraphStyle.Heading6,
                "Heading7" => WordParagraphStyle.Heading7,
                "Heading8" => WordParagraphStyle.Heading8,
                "Heading9" => WordParagraphStyle.Heading9,
                "ListParagraph" => WordParagraphStyle.ListParagraph,
                "Title" => WordParagraphStyle.Title,
                "Subtitle" => WordParagraphStyle.Subtitle,
                _ => WordParagraphStyle.Custom,
            };
        }
        /// <summary>
        /// This method is used to simplify creating TOC List with Headings
        /// </summary>
        /// <param name="level"></param>
        /// <returns></returns>
        /// <exception cref="ArgumentOutOfRangeException"></exception>
        internal static WordParagraphStyle GetStyle(int level) {
            switch (level) {
                case 0: return WordParagraphStyle.Heading1;
                case 1: return WordParagraphStyle.Heading2;
                case 2: return WordParagraphStyle.Heading3;
                case 3: return WordParagraphStyle.Heading4;
                case 4: return WordParagraphStyle.Heading5;
                case 5: return WordParagraphStyle.Heading6;
                case 6: return WordParagraphStyle.Heading7;
                case 7: return WordParagraphStyle.Heading8;
                case 8: return WordParagraphStyle.Heading9;
            }
            throw new ArgumentOutOfRangeException("Level too high or too low: " + level + ". Only between 0 and 8 is possible.");
        }
    }
}
