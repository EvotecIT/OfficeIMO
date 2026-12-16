using System.Globalization;
using System.Text;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Word.Html {
    internal partial class WordToHtmlConverter {
        /// <summary>
        /// The page's paragraph rule gives every paragraph the spacing of the default paragraph style, so a paragraph
        /// whose style, table style or the document defaults give it other spacing writes its own.
        /// </summary>
        private static string GetDocumentSpacingCss(WordDocument document, WordHtmlExportOptions options) {
            if (!options.IncludeParagraphSpacingStyles || options.DocumentOutput.Shell == OfficeHtmlShell.Fragment ||
                options.DocumentOutput.DefaultStyles != OfficeHtmlStyleDelivery.Inline) {
                return string.Empty;
            }

            (int before, int after) = DefaultParagraphSpacing(document);
            string beforeCss = SpacingCss(before);
            string afterCss = SpacingCss(after);
            // Word's single line is the body font's own line height, not the theme's.
            string? lineHeight = LineHeightCss(DefaultLineSpacing(document), WordLineHeight.GetSingleLineRatio(GetStyledBodyFont(document, options)));
            // The document shells space paragraphs through these custom properties, so override them as well as the rules.
            var css = new StringBuilder(":root{--office-paragraph-before:").Append(beforeCss)
                .Append(";--office-paragraph-after:").Append(afterCss);
            if (lineHeight != null) {
                css.Append(";--office-line-spacing:").Append(lineHeight);
            }
            css.Append('}');
            // The document shell's stylesheet spaces body text under its body class, so the rules name it too, and come
            // after it. A paragraph in a list item, such as a note's, keeps no margin.
            if (lineHeight != null) {
                css.Append("body,body.officeimo-html{line-height:").Append(lineHeight).Append('}');
            }
            css.Append("p,body.officeimo-html p{margin-top:").Append(beforeCss).Append(";margin-bottom:").Append(afterCss).Append('}')
                .Append("body.officeimo-html li>p{margin:0}");
            return css.ToString();
        }

        /// <summary>
        /// The font the page's stylesheet gives the body: the export's own font, otherwise the default paragraph style's.
        /// The body can carry another font directly, when most runs name it.
        /// </summary>
        private static string? GetStyledBodyFont(WordDocument document, WordHtmlExportOptions options) {
            if (!string.IsNullOrWhiteSpace(options.FontFamily)) {
                return options.FontFamily;
            }
            return ResolveStyleFont(document, document.ResolveBuiltInStyleId("Normal"));
        }

        /// <summary>The spacing in twips before and after a paragraph of the default paragraph style outside a table.</summary>
        private static (int Before, int After) DefaultParagraphSpacing(WordDocument document) =>
            ResolveSpacing(DefaultParagraphSources(document));

        /// <summary>The line spacing of a paragraph of the default paragraph style outside a table.</summary>
        private static OfficeLineSpacing DefaultLineSpacing(WordDocument document) =>
            ResolveLineSpacing(DefaultParagraphSources(document));

        /// <summary>
        /// The line spacing of <paramref name="paragraph"/>, through its direct formatting, paragraph style, table style
        /// and the document defaults.
        /// </summary>
        private static OfficeLineSpacing ParagraphLineSpacing(WordParagraph paragraph) =>
            ResolveLineSpacing(WordRunFormatting.EnumerateEffectiveParagraphPropertySources(paragraph));

        private static IEnumerable<OfficeXmlNode> DefaultParagraphSources(WordDocument document) {
            OfficeXmlNode styles = WordRunFormatting.GetStylesRoot(document);
            return WordRunFormatting.GetStyleChain(styles, null, "paragraph")
                .Select(_ => _.WChild("pPr"))
                .Append(styles.WChild("docDefaults").WChild("pPrDefault").WChild("pPr"));
        }

        // The first source that sets the line decides it. Word lays out single lines where none does.
        private static OfficeLineSpacing ResolveLineSpacing(IEnumerable<OfficeXmlNode> sources) {
            foreach (OfficeXmlNode properties in sources) {
                OfficeXmlNode spacing = properties.WChild("spacing");
                string? line = spacing.WAttr("line");
                if (line != null && WordLineSpacing.Read(line, spacing.WAttr("lineRule")) is OfficeLineSpacing lineSpacing) {
                    return lineSpacing;
                }
            }
            return OfficeLineSpacing.Multiple(1);
        }

        /// <summary>The CSS <c>line-height</c> of Word's line spacing in lines of <paramref name="singleLineRatio"/>, or null for none.</summary>
        private static string? LineHeightCss(OfficeLineSpacing lineSpacing, double singleLineRatio) {
            if (lineSpacing.MultipleValue is double multiple && multiple > 0) {
                return WordLineHeight.ToCssLineHeight(multiple, singleLineRatio).ToString("0.####", CultureInfo.InvariantCulture);
            }
            if (lineSpacing.Height is global::OfficeIMO.OfficeLength height && height != global::OfficeIMO.OfficeLength.Zero) {
                // CSS has no minimum line-height mode, so at least is drawn as exactly.
                return SpacingCss(checked((int)height.ToTwips()));
            }
            return null;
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
