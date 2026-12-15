using OfficeIMO.Html;
using OfficeIMO.Html.Css;
using System.Xml.Linq;

namespace OfficeIMO.Fb2;

internal static partial class Fb2Reader {
    private sealed partial class Projection {
        private static readonly char[] CssWhitespace = { ' ', '\t', '\n', '\f', '\r' };
        private readonly Dictionary<string, Dictionary<string, string>> _styles = new(StringComparer.Ordinal);

        private void ReadStyles(XElement root) {
            foreach (XElement element in root.Elements(Fb + "stylesheet")) {
                token.ThrowIfCancellationRequested();
                bool omitted = true;
                if (string.Equals((string?)element.Attribute("type"), "text/css", StringComparison.OrdinalIgnoreCase)) {
                    try {
                        var sheet = HtmlCssSyntaxParser.ParseStyleSheet(element.Value, cancellationToken: token);
                        omitted = sheet.Diagnostics.Count != 0;
                        foreach (var node in sheet.Contents) {
                            if (node is not HtmlCssQualifiedRule rule) {
                                omitted = true;
                                continue;
                            }
                            string selector = rule.PreludeText.Trim(CssWhitespace);
                            if (selector.Length < 2 || selector.Length > 129 || selector[0] != '.' ||
                                selector.Skip(1).Any(c => !char.IsLetterOrDigit(c) && c != '-' && c != '_')) {
                                omitted = true;
                                continue;
                            }
                            string name = selector.Substring(1);
                            if (!_styles.TryGetValue(name, out var properties))
                                _styles[name] = properties = new Dictionary<string, string>();
                            omitted |= ReadFormatting(rule.Contents, properties);
                        }
                    } catch (HtmlLimitExceededException exception) when (exception.Owner == OfficeLimitOwners.CssSyntax) {
                        omitted = true;
                    }
                }
                if (omitted) Report("FB2_STYLE_OMITTED", "Some stylesheet rules are outside the supported formatting profile.");
            }
        }

        private static bool ReadFormatting(IEnumerable<HtmlCssSyntaxNode> nodes, Dictionary<string, string> properties) {
            bool omitted = false;
            foreach (var node in nodes) {
                if (node is not HtmlCssDeclaration declaration || declaration.IsImportant) {
                    omitted = true;
                    continue;
                }
                string name = declaration.Name.ToLowerInvariant();
                string value = declaration.ValueText.Trim(CssWhitespace).ToLowerInvariant();
                bool allowed = name switch {
                    "font-weight" => value is "bold" or "normal" or "400" or "700",
                    "font-style" => value is "italic" or "normal" or "oblique",
                    "text-decoration" => value is "underline" or "line-through" or "none",
                    "text-align" => value is "left" or "right" or "center" or "justify",
                    _ => false
                };
                if (allowed) properties[name] = value;
                else omitted = true;
            }
            return omitted;
        }

        private XElement ApplyFormatting(XElement source, XElement target) {
            var properties = new Dictionary<string, string>();
            if (source.Name == Fb + "style") {
                string name = (string?)source.Attribute("name") ?? "";
                if (_styles.TryGetValue(name, out var named)) properties = new Dictionary<string, string>(named);
                else Report("FB2_STYLE_OMITTED", "The named style could not be resolved.", "style/@name");
            }
            if ((string?)source.Attribute("style") is { } inline) {
                bool omitted;
                try {
                    var block = HtmlCssSyntaxParser.ParseStyleBlock(inline, cancellationToken: token);
                    omitted = ReadFormatting(block.Contents, properties) || block.Diagnostics.Count != 0;
                } catch (HtmlLimitExceededException exception) when (exception.Owner == OfficeLimitOwners.CssSyntax) {
                    omitted = true;
                }
                if (omitted) Report("FB2_STYLE_OMITTED", "Some inline formatting was omitted.", source.Name.LocalName + "/@style");
            }
            // The static book exports keep semantic markup but discard CSS. Nest combined
            // styles and leave the anchor and language on the outer element.
            XElement content = target;
            if (target.Name.LocalName == "span" && source.Name == Fb + "style") {
                void Emphasize(string property, string tag) {
                    if (content.Name.LocalName == "span") content.Name = tag;
                    else {
                        var inner = new XElement(tag);
                        content.Add(inner);
                        content = inner;
                    }
                    properties.Remove(property);
                }
                if (properties.TryGetValue("font-weight", out var weight) && weight is "bold" or "700")
                    Emphasize("font-weight", "strong");
                if (properties.TryGetValue("font-style", out var slant) && slant == "italic")
                    Emphasize("font-style", "em");
            }
            if (properties.Count > 0)
                target.SetAttributeValue("style", string.Join("; ", properties.Select(pair => pair.Key + ": " + pair.Value)));
            return content;
        }
    }
}
