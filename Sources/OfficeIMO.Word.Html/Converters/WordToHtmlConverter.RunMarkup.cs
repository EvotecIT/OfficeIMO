using AngleSharp.Dom;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Word.Html {
    internal partial class WordToHtmlConverter {
        // Inline wrappers that mean the same thing when two neighbours with the same attributes become one.
        private static readonly HashSet<string> MergeableInlineElements = new(StringComparer.OrdinalIgnoreCase) {
            "span", "strong", "em", "b", "i", "u", "s", "code", "sup", "sub", "mark", "a", "q", "del", "ins", "small", "abbr", "cite"
        };

        /// <summary>
        /// Joins neighbouring inline elements that carry the same tag and attributes, as Word's runs split only by
        /// editing history (<c>w:rsid</c>) or spell-check produce, then joins their text.
        /// </summary>
        private static void MergeAdjacentInlineElements(IElement container) {
            INode? current = container.FirstChild;
            while (current != null) {
                INode? next = current.NextSibling;
                if (current is IElement element && next is IElement following && CanMerge(element, following)) {
                    while (following.FirstChild is { } child) element.AppendChild(child);
                    following.Remove();
                    continue;
                }
                if (current is IElement inner && MergeableInlineElements.Contains(inner.LocalName)) MergeAdjacentInlineElements(inner);
                current = next;
            }
            container.Normalize();
        }

        private static bool CanMerge(IElement first, IElement second) {
            if (!MergeableInlineElements.Contains(first.LocalName) ||
                !string.Equals(first.LocalName, second.LocalName, StringComparison.Ordinal) ||
                first.Attributes.Length != second.Attributes.Length ||
                first.HasAttribute("id") || second.HasAttribute("id")) {
                return false;
            }
            // Each quotation keeps its own quotation marks.
            if (string.Equals(first.LocalName, "q", StringComparison.Ordinal)) return false;
            // Two page breaks leave an empty page between them.
            if (first.ClassList.Contains(HtmlWordRoundTripMarkers.PageBreakClass)) return false;
            // Tab boxes and fillers are laid out one per tab.
            if ((first.GetAttribute("class") ?? string.Empty).IndexOf("officeimo-tab", StringComparison.Ordinal) >= 0) return false;
            foreach (IAttr attribute in first.Attributes) {
                if (!string.Equals(second.GetAttribute(attribute.Name), attribute.Value, StringComparison.Ordinal)) return false;
            }
            return true;
        }

        /// <summary>
        /// The direct run font that covers more than half of the body text, or null. Word documents written by other
        /// tools often repeat the font on every run; it goes on <c>body</c> once instead.
        /// </summary>
        private static string? FindDominantRunFont(WordDocument document) {
            OfficeXmlNode body = document.BodyNode();
            if (body.IsNone) return null;
            var lengths = new Dictionary<string, long>(StringComparer.OrdinalIgnoreCase);
            long total = 0;
            foreach (OfficeXmlNode run in body.DescendantElements()) {
                if (!run.IsW("r") || !run.IsModelElement()) continue;
                long length = 0;
                foreach (OfficeXmlNode text in run.WElements("t")) length += text.InnerText.Length;
                if (length == 0) continue;
                total += length;
                string? font = run.WChild("rPr").WChild("rFonts").WAttr("ascii");
                if (string.IsNullOrWhiteSpace(font)) continue;
                lengths.TryGetValue(font!.Trim(), out long sum);
                lengths[font.Trim()] = sum + length;
            }
            if (total == 0 || lengths.Count == 0) return null;
            KeyValuePair<string, long> top = lengths.OrderByDescending(_ => _.Value).First();
            return top.Value * 2 > total ? top.Key : null;
        }

        /// <summary>The font a paragraph or character style chain names, without the document defaults.</summary>
        private static string? ResolveOwnStyleFont(WordDocument document, string? styleId, string type) {
            if (string.IsNullOrEmpty(styleId) || !document.HasStylesPart()) return null;
            foreach (OfficeXmlNode style in WordStyleCatalog.For(document).StyleChainNodes(styleId, type)) {
                string? font = ResolveRunFonts(style.WChild("rPr").WChild("rFonts"), document);
                if (font != null) return font;
            }
            return null;
        }

        /// <summary>Wraps a run in one span carrying all its inline CSS, reserving each part under its own budget source.</summary>
        private static IElement? CreateRunStyleSpan(IDocument htmlDoc, INode node, List<(string Css, string Source)> parts) {
            if (parts.Count == 0) return null;
            for (int i = 0; i < parts.Count; i++) {
                // A separator sits only between parts.
                long separator = i == 0 ? 0L : 1L;
                ReserveOutputCharacters(htmlDoc, GetHtmlEncodedLength(parts[i].Css, attributeValue: true) + separator,
                    "Generated HTML attributes exceed the configured output-character limit before DOM construction.", parts[i].Source);
            }
            IElement span = CreateOutputElement(htmlDoc, "span");
            SetOutputAttributeAfterValueReservation(htmlDoc, span, "style", string.Join(";", parts.Select(_ => _.Css)), parts[0].Source);
            span.AppendChild(node);
            return span;
        }
    }
}
