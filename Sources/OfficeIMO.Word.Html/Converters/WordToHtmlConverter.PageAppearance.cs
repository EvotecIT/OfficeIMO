using System.Globalization;
using System.Text;
using AngleSharp.Dom;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Word.Html {
    internal partial class WordToHtmlConverter {
        private static readonly string[] PageBorderSides = { "top", "right", "bottom", "left" };

        /// <summary>
        /// Draws a section's page borders (<c>w:pgBorders</c>) as a box over its page. A border measured
        /// from the text sits its space outside the margins; one measured from the page sits its space
        /// inside the page edge. Returns null when the section has no visible page border.
        /// </summary>
        private static IElement? CreatePageBorders(IDocument htmlDoc, WordSection section, long marginTop, long marginRight, long marginBottom, long marginLeft,
            WordHtmlExportOptions options) {
            OfficeXmlNode borders = WordSection.FindSectionChild(section.SectionNode, "pgBorders");
            if (borders.IsNone) return null;

            bool fromPage = borders.WAttr("offsetFrom") == "page";
            long[] margins = { marginTop, marginRight, marginBottom, marginLeft };
            var styles = new List<string> { "position:absolute", "pointer-events:none" };
            var insets = new List<string>();
            var spaces = new List<string>();
            bool visible = false, approximated = false;
            for (int index = 0; index < PageBorderSides.Length; index++) {
                string side = PageBorderSides[index];
                OfficeXmlNode edge = borders.WChild(side);
                string? token = edge.WVal();
                double space = ParseNumber(edge.WAttr("space")) ?? 0D;
                double width = 0D;
                if (token != null && token != "none" && token != "nil") {
                    double linePoints = (ParseNumber(edge.WAttr("sz")) ?? 4D) / 8D;
                    width = WordBorderCss.ToCssWidthPoints(token, linePoints);
                    // A theme colour wins over the stored RGB, which is only its fallback.
                    string? color = NormalizeSixDigitHexColor(WordConverterNodes.ResolveBorderColorHex(edge, section._document));
                    styles.Add($"border-{side}:{WordBorderCss.FormatPoints(width)} {WordBorderCss.ToCssStyle(token)} {(color != null ? "#" + color : "black")}");
                    visible = true;
                    // These styles have a CSS style of their own; art borders and the other patterns take the nearest one.
                    approximated |= token is not ("single" or "thick" or "dashed" or "dotted" or "double" or "threeDEngrave" or "threeDEmboss" or "inset" or "outset");
                }
                double inset = fromPage ? space : Math.Max(0D, margins[index] / 20D - space - width);
                insets.Add($"{side}:{WordBorderCss.FormatPoints(inset)}");
                spaces.Add(space.ToString("0.##", CultureInfo.InvariantCulture));
            }
            if (!visible) return null;
            const string patternCode = "word-page-border-pattern-approximated";
            if (approximated && !options.ConversionReport.Diagnostics.Any(diagnostic => diagnostic.Code == patternCode)) {
                AddExportDiagnostic(options, patternCode,
                    "Word page border patterns and art borders without a CSS equivalent are represented by the nearest CSS border style.",
                    OfficeConversionLossKind.Approximation);
            }

            IElement element = CreateOutputElement(htmlDoc, "div");
            SetOutputAttribute(htmlDoc, element, "class", HtmlWordRoundTripMarkers.PageBorderClass, "PageBorders:class");
            SetOutputAttribute(htmlDoc, element, HtmlWordRoundTripMarkers.PageBorderOffsetAttribute, fromPage ? "page" : "text", "PageBorders:offset");
            SetOutputAttribute(htmlDoc, element, HtmlWordRoundTripMarkers.PageBorderSpaceAttribute, string.Join(" ", spaces), "PageBorders:space");
            SetOutputAttribute(htmlDoc, element, "style", string.Join(";", styles.Concat(insets)), "PageBorders:style");
            return element;
        }

        private static bool SamePageSize(WordSection first, WordSection second) =>
            first.PageSetup.Size.Width == second.PageSetup.Size.Width && first.PageSetup.Size.Height == second.PageSetup.Size.Height;

        private static double? ParseNumber(string? value) =>
            double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out double number) ? number : null;

        /// <summary>
        /// The print page of each section, in order: null for a section on the first section's paper, else a named
        /// page for a later section on other paper.
        /// </summary>
        private static List<string?> GetSectionPageNames(WordDocument document) {
            var names = new List<string?>();
            WordSection? first = null;
            foreach (WordSection section in WordDocumentTraversal.EnumerateSections(document)) {
                if (first == null) {
                    first = section;
                    names.Add(null);
                    continue;
                }
                names.Add(SamePageSize(first, section) ? null : "word-section-" + (names.Count + 1).ToString(CultureInfo.InvariantCulture));
            }
            return names;
        }

        /// <summary>
        /// The print rules for the page boxes: the first section's page size, a named page for each later section
        /// on other paper, no printer margin since the page box carries its own, and no body padding around the pages.
        /// They are part of the default styles, so they are left out when the caller brings its own.
        /// </summary>
        private static string GetPageRulesCss(WordDocument document) {
            var rules = new StringBuilder("@media print{body{margin:0;padding:0}}");
            List<string?> names = GetSectionPageNames(document);
            int index = 0;
            foreach (WordSection section in WordDocumentTraversal.EnumerateSections(document)) {
                string? name = index < names.Count ? names[index] : null;
                bool first = index == 0;
                index++;
                if (!first && name == null) continue;
                if (section.PageSetup.Size.Width is not { } width || section.PageSetup.Size.Height is not { } height) continue;
                rules.Append("@page");
                if (name != null) rules.Append(' ').Append(name);
                rules.Append("{size:").Append(WordBorderCss.FormatPoints(width.ToPoints())).Append(' ')
                    .Append(WordBorderCss.FormatPoints(height.ToPoints())).Append(";margin:0}");
            }
            return rules.ToString();
        }
    }
}
