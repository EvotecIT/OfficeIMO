namespace OfficeIMO.PowerPoint {
    public partial class PowerPointTableCell {
        /// <summary>
        ///     Adds a bulleted paragraph to the table cell.
        /// </summary>
        public PowerPointParagraph AddBullet(string text, char bulletChar = '\u2022', int level = 0, Action<PowerPointParagraph>? configure = null) {
            PowerPointParagraph paragraph = AddParagraph(text ?? string.Empty);
            paragraph.SetBullet(bulletChar);
            if (level > 0) {
                paragraph.Level = level;
            }

            PowerPointListParagraphDefaults.Apply(paragraph);
            configure?.Invoke(paragraph);
            return paragraph;
        }

        /// <summary>
        ///     Adds a bulleted list to the table cell.
        /// </summary>
        public IReadOnlyList<PowerPointParagraph> AddList(IEnumerable<string> bullets, int level = 0, char bulletChar = '\u2022', Action<PowerPointParagraph>? configure = null) {
            ArgumentNullException.ThrowIfNull(bullets);

            var results = new List<PowerPointParagraph>();
            foreach (string bullet in bullets) {
                results.Add(AddBullet(bullet ?? string.Empty, bulletChar, level, configure));
            }

            return results;
        }

        /// <summary>
        ///     Replaces all table-cell paragraphs with a bulleted list.
        /// </summary>
        public IReadOnlyList<PowerPointParagraph> SetBullets(IEnumerable<string> bullets, int level = 0, char bulletChar = '\u2022', Action<PowerPointParagraph>? configure = null) {
            ArgumentNullException.ThrowIfNull(bullets);

            return ReplaceTableCellParagraphs(bullets, (bullet, templateParagraph) => {
                PowerPointParagraph paragraph = AppendParagraph(EnsureTextBody(), bullet ?? string.Empty, templateParagraph);
                paragraph.SetBullet(bulletChar);
                if (level > 0) {
                    paragraph.Level = level;
                }

                PowerPointListParagraphDefaults.Apply(paragraph);
                configure?.Invoke(paragraph);
                return paragraph;
            });
        }

        /// <summary>
        ///     Adds a numbered paragraph to the table cell.
        /// </summary>
#pragma warning disable RS0026, RS0027 // The overloads take different first arguments, so no call is ambiguous.
        public PowerPointParagraph AddNumberedItem(string text, PowerPointNumberingScheme style, int start = 1, int level = 0, Action<PowerPointParagraph>? configure = null) {
#pragma warning restore RS0026, RS0027
            PowerPointParagraph paragraph = AddParagraph(text ?? string.Empty);
            paragraph.SetNumbered(style, start);
            if (level > 0) {
                paragraph.Level = level;
            }

            PowerPointListParagraphDefaults.Apply(paragraph);
            configure?.Invoke(paragraph);
            return paragraph;
        }

        /// <summary>
        ///     Adds a numbered paragraph to the table cell using the default numbering style.
        /// </summary>
#pragma warning disable RS0026, RS0027 // The overloads take different first arguments, so no call is ambiguous.
        public PowerPointParagraph AddNumberedItem(string text, int start = 1, int level = 0, Action<PowerPointParagraph>? configure = null) {
#pragma warning restore RS0026, RS0027
            return AddNumberedItem(text, PowerPointNumberingScheme.ArabicPeriod, start, level, configure);
        }

        /// <summary>
        ///     Adds a numbered list to the table cell.
        /// </summary>
#pragma warning disable RS0026, RS0027 // The overloads take different first arguments, so no call is ambiguous.
        public IReadOnlyList<PowerPointParagraph> AddNumberedList(IEnumerable<string> items, PowerPointNumberingScheme style, int start = 1, int level = 0, Action<PowerPointParagraph>? configure = null) {
#pragma warning restore RS0026, RS0027
            ArgumentNullException.ThrowIfNull(items);

            var results = new List<PowerPointParagraph>();
            bool first = true;
            foreach (string item in items) {
                PowerPointParagraph paragraph = AddParagraph(item ?? string.Empty);
                if (first) {
                    paragraph.SetNumbered(style, start);
                    first = false;
                } else {
                    paragraph.SetNumbered(style);
                }

                if (level > 0) {
                    paragraph.Level = level;
                }

                PowerPointListParagraphDefaults.Apply(paragraph);
                configure?.Invoke(paragraph);
                results.Add(paragraph);
            }

            return results;
        }

        /// <summary>
        ///     Adds a numbered list to the table cell using the default numbering style.
        /// </summary>
#pragma warning disable RS0026, RS0027 // The overloads take different first arguments, so no call is ambiguous.
        public IReadOnlyList<PowerPointParagraph> AddNumberedList(IEnumerable<string> items, int start = 1, int level = 0, Action<PowerPointParagraph>? configure = null) {
#pragma warning restore RS0026, RS0027
            return AddNumberedList(items, PowerPointNumberingScheme.ArabicPeriod, start, level, configure);
        }

        /// <summary>
        ///     Replaces all table-cell paragraphs with a numbered list.
        /// </summary>
#pragma warning disable RS0026, RS0027 // The overloads take different first arguments, so no call is ambiguous.
        public IReadOnlyList<PowerPointParagraph> SetNumberedList(IEnumerable<string> items, PowerPointNumberingScheme style, int start = 1, int level = 0, Action<PowerPointParagraph>? configure = null) {
#pragma warning restore RS0026, RS0027
            ArgumentNullException.ThrowIfNull(items);

            bool first = true;
            return ReplaceTableCellParagraphs(items, (item, templateParagraph) => {
                PowerPointParagraph paragraph = AppendParagraph(EnsureTextBody(), item ?? string.Empty, templateParagraph);
                if (first) {
                    paragraph.SetNumbered(style, start);
                    first = false;
                } else {
                    paragraph.SetNumbered(style);
                }

                if (level > 0) {
                    paragraph.Level = level;
                }

                PowerPointListParagraphDefaults.Apply(paragraph);
                configure?.Invoke(paragraph);
                return paragraph;
            });
        }

        /// <summary>
        ///     Replaces all table-cell paragraphs with a numbered list using the default numbering style.
        /// </summary>
#pragma warning disable RS0026, RS0027 // The overloads take different first arguments, so no call is ambiguous.
        public IReadOnlyList<PowerPointParagraph> SetNumberedList(IEnumerable<string> items, int start = 1, int level = 0, Action<PowerPointParagraph>? configure = null) {
#pragma warning restore RS0026, RS0027
            return SetNumberedList(items, PowerPointNumberingScheme.ArabicPeriod, start, level, configure);
        }
    }
}
