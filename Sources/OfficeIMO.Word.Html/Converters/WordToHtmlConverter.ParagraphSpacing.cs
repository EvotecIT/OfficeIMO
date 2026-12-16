using System.Globalization;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Word.Html {
    internal partial class WordToHtmlConverter {
        /// <summary>
        /// The page's paragraph rule gives every paragraph the spacing of the default paragraph style, so a paragraph
        /// whose style, table style or the document defaults give it other spacing writes its own.
        /// </summary>
        private static string GetDocumentSpacingCss(WordDocument document, WordHtmlExportOptions options) {
            if (!options.IncludeParagraphSpacingStyles) {
                return string.Empty;
            }

            (int before, int after) = DefaultParagraphSpacing(document);
            string beforeCss = SpacingCss(before);
            string afterCss = SpacingCss(after);
            // The document shells space paragraphs through these custom properties, so override them as well as the rule.
            return ":root{--office-paragraph-before:" + beforeCss + ";--office-paragraph-after:" + afterCss + "}"
                + "p{margin-top:" + beforeCss + ";margin-bottom:" + afterCss + "}";
        }

        /// <summary>The spacing in twips before and after a paragraph of the default paragraph style outside a table.</summary>
        private static (int Before, int After) DefaultParagraphSpacing(WordDocument document) {
            OfficeXmlNode styles = WordRunFormatting.GetStylesRoot(document);
            IEnumerable<OfficeXmlNode> sources = WordRunFormatting.GetStyleChain(styles, null, "paragraph")
                .Select(_ => _.WChild("pPr"))
                .Append(styles.WChild("docDefaults").WChild("pPrDefault").WChild("pPr"));
            return ResolveSpacing(sources);
        }

        /// <summary>
        /// The spacing in twips before and after <paramref name="paragraph"/>, through its direct formatting, paragraph
        /// style, table style and the document defaults.
        /// </summary>
        private static (int Before, int After) ParagraphSpacing(WordParagraph paragraph) =>
            ResolveSpacing(WordRunFormatting.EnumerateEffectiveParagraphPropertySources(paragraph));

        /// <summary>
        /// Whether a paragraph writes its spacing: where it differs from what the page's rule gives the element, or where
        /// it is set directly and not zero, as it always was. With no page rule for the element, only a direct value is
        /// written, a zero too, as it overrides the element's own margin.
        /// </summary>
        private static bool WritesSpacing(OfficeLength? direct, int spacing, int? pageSpacing) {
            if (pageSpacing is int page) {
                return spacing != page || (direct.HasValue && spacing != 0);
            }
            return direct.HasValue;
        }

        private static string SpacingCss(int twips) {
            if (twips == 0) {
                return "0";
            }
            return (twips / 20.0).ToString("0.##", CultureInfo.InvariantCulture) + "pt";
        }

        // Before and after each come from the first source that sets them. Word leaves out the space that none sets.
        private static (int Before, int After) ResolveSpacing(IEnumerable<OfficeXmlNode> sources) {
            int? before = null;
            int? after = null;
            foreach (OfficeXmlNode properties in sources) {
                OfficeXmlNode spacing = properties.WChild("spacing");
                if (spacing.IsNone) {
                    continue;
                }
                before ??= ParseTwips(spacing.WAttr("before"));
                after ??= ParseTwips(spacing.WAttr("after"));
                if (before.HasValue && after.HasValue) {
                    break;
                }
            }
            return (before ?? 0, after ?? 0);
        }

        private static int? ParseTwips(string? value) {
            if (int.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out int twips)) {
                return twips;
            }
            return null;
        }
    }
}
