using AngleSharp.Dom;
using OfficeIMO.Word;
using System.Globalization;
using System.Text;

namespace OfficeIMO.Word.Html {
    internal partial class WordToHtmlConverter {
        private readonly struct HtmlListDefinition {
            internal HtmlListDefinition(string className, string listStyleType, int? leftIndentTwips) {
                ClassName = className;
                ListStyleType = listStyleType;
                LeftIndentTwips = leftIndentTwips;
            }

            internal string ClassName { get; }
            internal string ListStyleType { get; }
            internal int? LeftIndentTwips { get; }
        }

        private sealed class HtmlListDefinitions {
            internal readonly Dictionary<string, HtmlListDefinition> Rules = new(StringComparer.Ordinal);
            private readonly Dictionary<(string Name, string Style), string> _classes = new();
            private readonly Dictionary<string, int> _suffixes = new(StringComparer.Ordinal);

            internal string Register(string name, string style, int? indent) {
                if (_classes.TryGetValue((name, style), out string? existing)) return existing;
                string candidate = name;
                int suffix = _suffixes.TryGetValue(name, out int last) ? last : 1;
                while (Rules.ContainsKey(candidate))
                    candidate = name + "-" + (++suffix).ToString(CultureInfo.InvariantCulture);
                _suffixes[name] = suffix;
                _classes.Add((name, style), candidate);
                Rules.Add(candidate, new HtmlListDefinition(candidate, style, indent));
                return candidate;
            }
        }

        private static void ApplyListDefinition(
            IElement listElement,
            WordDocumentTraversal.ListInfo listInfo,
            string? listStyleType,
            HtmlListDefinitions listDefinitions, bool inline) {
            var effectiveStyle = string.IsNullOrWhiteSpace(listStyleType)
                ? listInfo.Ordered ? "decimal" : "disc"
                : listStyleType!;

            if (inline) {
                var declarations = new StringBuilder();
                AppendListDeclarations(declarations, effectiveStyle, listInfo.LeftIndentTwips);
                SetOutputAttribute(listElement, "style", declarations.ToString(), "ListDefinition:style");
            } else {
                // Labels that differ only in their punctuation have the same name, so later ones are counted.
                string className = listDefinitions.Register(BuildListDefinitionClass(listInfo, effectiveStyle), effectiveStyle, listInfo.LeftIndentTwips);
                AppendClass(listElement, className);
            }
            SetOutputAttribute(listElement, "data-word-list-level", listInfo.Level.ToString(CultureInfo.InvariantCulture), "ListDefinition:level");
            if (listInfo.LeftIndentTwips.HasValue) {
                SetOutputAttribute(listElement, "data-left-indent-twips", listInfo.LeftIndentTwips.Value.ToString(CultureInfo.InvariantCulture), "ListDefinition:left-indent");
            }
            if (listInfo.HangingIndentTwips.HasValue) {
                SetOutputAttribute(listElement, "data-hanging-indent-twips", listInfo.HangingIndentTwips.Value.ToString(CultureInfo.InvariantCulture), "ListDefinition:hanging-indent");
            }
        }

        private static void AppendListDeclarations(StringBuilder rule, string style, int? leftIndentTwips) {
            rule.Append("list-style-type:").Append(style).Append(';');
            if (leftIndentTwips.HasValue && leftIndentTwips.Value > 0) {
                rule.Append("padding-left:").Append(FormatListTwips(leftIndentTwips.Value)).Append(';');
            }
        }

        private static void AppendListDefinitions(
            IDocument htmlDoc,
            IElement head,
            HtmlListDefinitions listDefinitions,
            CancellationToken cancellationToken) {
            if (listDefinitions.Rules.Count == 0) {
                return;
            }

            var styleElement = CreateOutputElement(htmlDoc, "style");
            SetOutputAttribute(styleElement, "data-word-list-definitions", "true", "ListDefinitions:marker");
            var sb = new StringBuilder();
            foreach (var definition in listDefinitions.Rules.Values.OrderBy(definition => definition.ClassName, StringComparer.Ordinal)) {
                cancellationToken.ThrowIfCancellationRequested();
                var rule = new StringBuilder();
                rule.Append('.').Append(definition.ClassName).Append(" { ");
                AppendListDeclarations(rule, definition.ListStyleType, definition.LeftIndentTwips);
                rule.Append(" }\n");
                string ruleText = rule.ToString();
                ReserveOutputCharacters(
                    htmlDoc,
                    GetHtmlEncodedLength(ruleText, attributeValue: false),
                    "Generated list-definition CSS exceeds the configured output-character limit before DOM construction.",
                    "GeneratedListDefinitionCss");
                sb.Append(ruleText);
            }
            styleElement.TextContent = sb.ToString();
            head.AppendChild(styleElement);
        }

        private static string BuildListDefinitionClass(WordDocumentTraversal.ListInfo listInfo, string listStyleType) {
            var kind = listInfo.Ordered ? "ol" : "ul";
            var style = SlugListDefinitionPart(listStyleType);
            var indent = listInfo.LeftIndentTwips.HasValue && listInfo.LeftIndentTwips.Value > 0
                ? "-i" + listInfo.LeftIndentTwips.Value.ToString(CultureInfo.InvariantCulture)
                : string.Empty;
            var hanging = listInfo.HangingIndentTwips.HasValue && listInfo.HangingIndentTwips.Value > 0
                ? "-h" + listInfo.HangingIndentTwips.Value.ToString(CultureInfo.InvariantCulture)
                : string.Empty;
            return $"word-list-l{listInfo.Level.ToString(CultureInfo.InvariantCulture)}-{kind}-{style}{indent}{hanging}";
        }

        private static string FormatListTwips(int twips) {
            return (twips / 20d).ToString("0.##", CultureInfo.InvariantCulture) + "pt";
        }

        private static string SlugListDefinitionPart(string value) {
            var sb = new StringBuilder(value.Length);
            foreach (var ch in value.Trim().Trim('\'', '"').ToLowerInvariant()) {
                if ((ch >= 'a' && ch <= 'z') || (ch >= '0' && ch <= '9')) {
                    sb.Append(ch);
                } else if (ch == '-' || ch == '_') {
                    sb.Append(ch);
                } else {
                    sb.Append('-');
                }
            }

            var slug = sb.ToString().Trim('-');
            return string.IsNullOrEmpty(slug) ? "marker" : slug;
        }

        private static void AppendClass(IElement element, string className) {
            var existing = element.GetAttribute("class");
            if (string.IsNullOrWhiteSpace(existing)) {
                SetOutputAttribute(element, "class", className, "ListDefinition:class");
            } else if (!existing!.Split(new[] { ' ', '\t', '\r', '\n', '\f' }, StringSplitOptions.RemoveEmptyEntries).Contains(className, StringComparer.Ordinal)) {
                SetOutputAttribute(element, "class", existing + " " + className, "ListDefinition:class");
            }
        }
    }
}
