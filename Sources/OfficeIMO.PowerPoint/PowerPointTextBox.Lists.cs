
namespace OfficeIMO.PowerPoint {
    public partial class PowerPointTextBox {
        /// <summary>
        ///     Adds a bulleted list to the textbox.
        /// </summary>
        public IReadOnlyList<PowerPointParagraph> AddList(IEnumerable<string> bullets, int level = 0,
            char bulletChar = '\u2022', Action<PowerPointParagraph>? configure = null) {
            ArgumentNullException.ThrowIfNull(bullets);

            var results = new List<PowerPointParagraph>();
            foreach (string bullet in bullets) {
                PowerPointParagraph paragraph = AddParagraph(bullet ?? string.Empty);
                paragraph.SetBullet(bulletChar);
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
        ///     Replaces all paragraphs with a bulleted list.
        /// </summary>
        public IReadOnlyList<PowerPointParagraph> SetBullets(IEnumerable<string> bullets, int level = 0,
            char bulletChar = '\u2022', Action<PowerPointParagraph>? configure = null) {
            ArgumentNullException.ThrowIfNull(bullets);

            return ReplaceParagraphs(bullets, (bullet, templateParagraph) => {
                PowerPointParagraph paragraph = AppendParagraph(EnsureBody(), bullet ?? string.Empty, templateParagraph, out _);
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
        ///     Adds a numbered list to the textbox.
        /// </summary>
#pragma warning disable RS0026, RS0027 // The overloads take different first arguments, so no call is ambiguous.
        public IReadOnlyList<PowerPointParagraph> AddNumberedList(IEnumerable<string> items,
#pragma warning restore RS0026, RS0027
            PowerPointNumberingScheme style, int start = 1,
            int level = 0, Action<PowerPointParagraph>? configure = null) {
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
        ///     Adds a numbered list to the textbox using the default numbering style.
        /// </summary>
#pragma warning disable RS0026, RS0027 // The overloads take different first arguments, so no call is ambiguous.
        public IReadOnlyList<PowerPointParagraph> AddNumberedList(IEnumerable<string> items,
#pragma warning restore RS0026, RS0027
            int start = 1, int level = 0, Action<PowerPointParagraph>? configure = null) {
            return AddNumberedList(items, PowerPointNumberingScheme.ArabicPeriod, start, level, configure);
        }

        /// <summary>
        ///     Replaces all paragraphs with a numbered list.
        /// </summary>
#pragma warning disable RS0026, RS0027 // The overloads take different first arguments, so no call is ambiguous.
        public IReadOnlyList<PowerPointParagraph> SetNumberedList(IEnumerable<string> items,
#pragma warning restore RS0026, RS0027
            PowerPointNumberingScheme style, int start = 1,
            int level = 0, Action<PowerPointParagraph>? configure = null) {
            ArgumentNullException.ThrowIfNull(items);

            bool first = true;
            return ReplaceParagraphs(items, (item, templateParagraph) => {
                PowerPointParagraph paragraph = AppendParagraph(EnsureBody(), item ?? string.Empty, templateParagraph, out _);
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
        ///     Replaces all paragraphs with a numbered list using the default numbering style.
        /// </summary>
#pragma warning disable RS0026, RS0027 // The overloads take different first arguments, so no call is ambiguous.
        public IReadOnlyList<PowerPointParagraph> SetNumberedList(IEnumerable<string> items,
#pragma warning restore RS0026, RS0027
            int start = 1, int level = 0, Action<PowerPointParagraph>? configure = null) {
            return SetNumberedList(items, PowerPointNumberingScheme.ArabicPeriod, start, level, configure);
        }

        /// <summary>
        ///     Adds a new bulleted paragraph to the textbox.
        /// </summary>
        [PowerForge.Fluent.FluentScope]
        public PowerPointParagraph AddBullet(string text) {
            PowerPointParagraph paragraph = AddParagraph(text);
            paragraph.SetBullet();
            PowerPointListParagraphDefaults.Apply(paragraph);
            return paragraph;
        }

        /// <summary>
        ///     Adds a numbered item to the textbox.
        /// </summary>
        [PowerForge.Fluent.FluentScope]
#pragma warning disable RS0026, RS0027 // The overloads take different first arguments, so no call is ambiguous.
        public PowerPointParagraph AddNumberedItem(string text, PowerPointNumberingScheme style, int start = 1) {
#pragma warning restore RS0026, RS0027
            PowerPointParagraph paragraph = AddParagraph(text);
            paragraph.SetNumbered(style, start);
            PowerPointListParagraphDefaults.Apply(paragraph);
            return paragraph;
        }

        /// <summary>
        ///     Adds a numbered item to the textbox using the default numbering style.
        /// </summary>
        [PowerForge.Fluent.FluentScope]
#pragma warning disable RS0026, RS0027 // The overloads take different first arguments, so no call is ambiguous.
        public PowerPointParagraph AddNumberedItem(string text, int start = 1) {
#pragma warning restore RS0026, RS0027
            PowerPointParagraph paragraph = AddParagraph(text);
            paragraph.SetNumbered(start);
            PowerPointListParagraphDefaults.Apply(paragraph);
            return paragraph;
        }
    }
}
