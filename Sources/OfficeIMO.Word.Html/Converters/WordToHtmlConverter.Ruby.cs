using AngleSharp.Dom;
using System.Globalization;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Word.Html {
    internal partial class WordToHtmlConverter {
        private static bool TryCreateRubyNode(IDocument htmlDoc, WordParagraph run, WordHtmlExportOptions options, out INode node) {
            node = htmlDoc.CreateTextNode(string.Empty);
            OfficeXmlNode ruby = run.RunNode().ModelChild("ruby");
            if (ruby.IsNone) {
                return false;
            }

            OfficeXmlNode rubyBase = ruby.ModelChild("rubyBase");
            OfficeXmlNode rubyContent = ruby.ModelChild("rt");
            var baseRuns = VisibleRubyRuns(htmlDoc, run, rubyBase, options).ToList();
            var annotationRuns = VisibleRubyRuns(htmlDoc, run, rubyContent, options).ToList();
            if (baseRuns.Count == 0) return true;
            if (annotationRuns.Count == 0) {
                var span = CreateOutputElement(htmlDoc, "span");
                AppendRubyRuns(htmlDoc, span, baseRuns, options);
                node = span;
                return true;
            }

            var rubyElement = CreateOutputElement(htmlDoc, "ruby");
            var baseElement = CreateOutputElement(htmlDoc, "rb");
            AppendRubyRuns(htmlDoc, baseElement, baseRuns, options);
            rubyElement.AppendChild(baseElement);

            var annotationElement = CreateOutputElement(htmlDoc, "rt");
            AppendRubyRuns(htmlDoc, annotationElement, annotationRuns, options);
            rubyElement.AppendChild(annotationElement);

            node = rubyElement;
            return true;
        }

        private static IEnumerable<OfficeXmlNode> VisibleRubyRuns(IDocument htmlDoc, WordParagraph owner,
            OfficeXmlNode source, WordHtmlExportOptions options) {
            // The base and the annotation can hold fields and links; a field shows its result only.
            var fields = new WordComplexFieldRunVisibility();
            foreach (OfficeXmlNode run in RubyRuns(source)) {
                OfficeXmlNode visible = fields.GetVisibleRun(run, out _);
                if (visible.Exists && VisibleRuns(htmlDoc, new[] { owner._document.RunView(owner.Node(), run) }, options).Any()) yield return visible;
            }
        }

        private static IEnumerable<OfficeXmlNode> RubyRuns(OfficeXmlNode container) {
            foreach (OfficeXmlNode child in container.SelectedChildren()) {
                if (child.IsW("r")) yield return child;
                else if (child.NamespaceId == WordXml.W && child.LocalName is not ("del" or "moveFrom")) {
                    foreach (OfficeXmlNode run in RubyRuns(child)) yield return run;
                }
            }
        }

        private static void AppendRubyRuns(
            IDocument htmlDoc,
            IElement target,
            IEnumerable<OfficeXmlNode> source,
            WordHtmlExportOptions options) {
            foreach (OfficeXmlNode run in source) {
                INode node = htmlDoc.CreateTextNode(WordParagraph.ReadVisibleText(run));
                OfficeXmlNode properties = run.ModelChild("rPr");
                if (properties.IsNone) {
                    target.AppendChild(node);
                    continue;
                }
                if (IsEnabled(properties.ModelChild("b"))) node = WrapRubyNode(htmlDoc, "strong", node);
                if (IsEnabled(properties.ModelChild("i"))) node = WrapRubyNode(htmlDoc, "em", node);
                if (IsEnabled(properties.ModelChild("dstrike"))) {
                    var span = CreateOutputElement(htmlDoc, "span");
                    SetOutputAttribute(htmlDoc, span, "style", "text-decoration-line:line-through;text-decoration-style:double", "RubyRunFormatting:double-strike");
                    SetOutputAttribute(htmlDoc, span, "data-officeimo-word-double-strike", "true", "RubyRunFormatting:double-strike-metadata");
                    span.AppendChild(node);
                    node = span;
                } else if (IsEnabled(properties.ModelChild("strike"))) {
                    node = WrapRubyNode(htmlDoc, "s", node);
                }
                string? underline = properties.ModelChild("u").WVal();
                if (underline != null && underline != "none") {
                    WordUnderlineStyle wordUnderline = ParseUnderlineToken(underline);
                    if (wordUnderline == WordUnderlineStyle.Single) {
                        node = WrapRubyNode(htmlDoc, "u", node);
                    } else {
                        string cssStyle = MapWordUnderlineToCssStyle(wordUnderline);
                        var span = CreateOutputElement(htmlDoc, "span");
                        SetOutputAttribute(htmlDoc, span, "style", "text-decoration-line:underline;text-decoration-style:" + cssStyle, "RubyRunFormatting:underline");
                        SetOutputAttribute(htmlDoc, span, "data-officeimo-word-underline", wordUnderline.ToString(), "RubyRunFormatting:underline-metadata");
                        span.AppendChild(node);
                        node = span;
                        if (!IsExactCssUnderline(wordUnderline)) {
                            AddWordTextStyleApproximation(options, "word-underline-style-approximated", "Word underline style '" + wordUnderline + "' uses the closest CSS " + cssStyle + " pattern; private round-trip metadata retains the exact Word value.", "word:ruby-run");
                        }
                    }
                }
                string? verticalAlignment = properties.ModelChild("vertAlign").WVal();
                if (verticalAlignment == "superscript") {
                    node = WrapRubyNode(htmlDoc, "sup", node);
                } else if (verticalAlignment == "subscript") {
                    node = WrapRubyNode(htmlDoc, "sub", node);
                }

                bool isMarked = string.Equals(
                    properties.ModelChild("rStyle").WVal(),
                    HtmlSemanticStyleIds.MarkedText,
                    StringComparison.Ordinal);
                if (isMarked) node = WrapRubyNode(htmlDoc, "mark", node);

                var styles = new List<string>();
                string? color = NormalizeSixDigitHexColor(properties.ModelChild("color").WVal());
                if (options.IncludeRunColorStyles && color != null) styles.Add($"color:#{color}");
                if (int.TryParse(properties.ModelChild("sz").WVal(), NumberStyles.Integer, CultureInfo.InvariantCulture, out int halfPoints)) {
                    styles.Add($"font-size:{(halfPoints / 2D).ToString("0.###", CultureInfo.InvariantCulture)}pt");
                }
                string? font = properties.ModelChild("rFonts").WAttr("ascii") ?? properties.ModelChild("rFonts").WAttr("hAnsi");
                if (options.IncludeFontStyles && !string.IsNullOrWhiteSpace(font)) styles.Add($"font-family:{FontFamilyCss(font!)}");
                if (IsEnabled(properties.ModelChild("smallCaps"))) styles.Add("font-variant:small-caps");
                if (IsEnabled(properties.ModelChild("caps"))) styles.Add("text-transform:uppercase");
                if (properties.ModelChild("spacing").WInt32("val") is int twentiethPoints) {
                    styles.Add($"letter-spacing:{(twentiethPoints / 20D).ToString("0.###", CultureInfo.InvariantCulture)}pt");
                }
                if (options.IncludeRunHighlightStyles) {
                    string? shading = NormalizeSixDigitHexColor(properties.ModelChild("shd").WAttr("fill"));
                    string? highlight = GetHighlightCss(properties.ModelChild("highlight").WVal());
                    if (!string.IsNullOrEmpty(highlight) && !(isMarked && highlight == "#ffff00")) {
                        styles.Add($"background-color:{highlight}");
                    } else if (shading != null) {
                        styles.Add($"background-color:#{shading}");
                    }
                }
                if (styles.Count > 0) {
                    IElement span = CreateOutputElement(htmlDoc, "span");
                    SetOutputAttribute(span, "style", string.Join(";", styles), "RubyRun:style");
                    span.AppendChild(node);
                    node = span;
                }
                string? language = properties.ModelChild("lang").WVal();
                if (!string.IsNullOrWhiteSpace(language)) {
                    IElement span = CreateOutputElement(htmlDoc, "span");
                    SetOutputAttribute(span, "lang", language!, "RubyRun:language");
                    span.AppendChild(node);
                    node = span;
                }
                target.AppendChild(node);
            }
        }

        private static INode WrapRubyNode(IDocument htmlDoc, string tagName, INode child) {
            IElement wrapper = CreateOutputElement(htmlDoc, tagName);
            wrapper.AppendChild(child);
            return wrapper;
        }

        private static bool IsEnabled(OfficeXmlNode value) => value.Exists && WordXml.ParseOnOff(value.WVal()) != false;

        private static bool IsExplicitlyDisabled(OfficeXmlNode value) => value.Exists && WordXml.ParseOnOff(value.WVal()) == false;

        private static WordUnderlineStyle ParseUnderlineToken(string token) =>
            WordUnderlineStyleTokens.TryParse(token, out WordUnderlineStyle style)
                ? style
                : throw new ArgumentOutOfRangeException(nameof(token), token, "Unsupported Word underline value.");

        private static WordVerticalTextPosition ParseVerticalPositionToken(string token) =>
            WordOpenXmlValueTypeExtensions.TryParseOpenXmlValue(token, out WordVerticalTextPosition position)
                ? position
                : throw new ArgumentOutOfRangeException(nameof(token), token, "Unsupported Word vertical position value.");
    }
}
