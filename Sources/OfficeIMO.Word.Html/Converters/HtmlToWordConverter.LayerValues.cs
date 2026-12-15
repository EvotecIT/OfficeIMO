using AngleSharp.Dom;
using OfficeIMO.Html;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Word.Html;

internal partial class HtmlToWordConverter {
    // Paragraphs whose CSS line-height multiple still has to become a Word multiple, each once: a blockquote and
    // its paragraph can both set the line height of the same Word paragraph.
    private readonly List<WordParagraph> _fontRelativeLineHeights = new();
    private readonly HashSet<OfficeXmlNode> _fontRelativeLineHeightNodes = new();

    /// <summary>Replays effective values through the importer's existing paint and border mappings.</summary>
    private static void LowerMappedLayerValues(IElement element, Dictionary<string, string> properties) {
        if (properties.ContainsKey("background-color")) properties.Remove("background");
        if (properties.TryGetValue("background-image", out string? image) && image.Equals("none", StringComparison.OrdinalIgnoreCase)) {
            foreach (var property in properties.Where(pair => pair.Key.StartsWith("background-", StringComparison.OrdinalIgnoreCase)
                         && !pair.Key.Equals("background-color", StringComparison.OrdinalIgnoreCase)).ToArray()) {
                string initial = HtmlComputedStyleEngine.BackgroundInitialValue(property.Key);
                if (!string.IsNullOrEmpty(initial) && property.Value.Equals(initial, StringComparison.OrdinalIgnoreCase)) properties.Remove(property.Key);
            }
        }

        if (element.LocalName is not ("table" or "tr" or "td" or "th")) return;
        foreach (string side in new[] { "top", "right", "bottom", "left" }) {
            string prefix = "border-" + side;
            if (!properties.TryGetValue(prefix + "-style", out string? style)) continue;
            // A nonpainting side has no effective width or colour to approximate.
            string border;
            if (style.Equals("none", StringComparison.OrdinalIgnoreCase)) {
                border = "none";
            } else {
                if (!properties.TryGetValue(prefix + "-width", out string? width) ||
                    !properties.TryGetValue(prefix + "-color", out string? color)) continue;
                border = width + " " + style + " " + color;
            }
            if (!TryParseBorder(border, out _, out _, out _)) continue;
            properties[prefix] = border;
            properties.Remove(prefix + "-width");
            properties.Remove(prefix + "-style");
            properties.Remove(prefix + "-color");
        }
    }

    /// <summary>Retains source rhythm for bare text whose native paragraph is created by the importer.</summary>
    private void ApplyLayeredParagraphDefaults(WordParagraph paragraph, IElement? source) {
        if (!_useCanonicalLayerCascade) return;
        for (IElement? ancestor = source; ancestor != null; ancestor = ancestor.ParentElement) {
            if (ancestor.LocalName == "body" || IsBlockSpacingElement(ancestor.LocalName) || IsTableCellElement(ancestor.LocalName)) {
                ApplyParagraphLineHeight(paragraph, ParseElementBoxStyles(ancestor));
                return;
            }
        }
    }

    private void ApplyParagraphLineHeight(WordParagraph paragraph, CssStyleMapper.CssProperties parsed) {
        if (!parsed.LineHeight.HasValue) return;
        // CSS parsing is native-shaped; the Word owner interprets its units.
        paragraph.LineSpacing = WordLineSpacing.Read(
            parsed.LineHeight.Value.ToString(System.Globalization.CultureInfo.InvariantCulture),
            parsed.LineHeightRule);
        if (paragraph.LineSpacing?.MultipleValue != null && _fontRelativeLineHeightNodes.Add(paragraph.Node())) {
            _fontRelativeLineHeights.Add(paragraph);
        }
    }

    /// <summary>
    /// A CSS line-height number is a multiple of the font size, while a Word line multiple is a multiple of the
    /// font's own single line height. Once a paragraph's runs and style are in place, its font is known and the
    /// CSS multiple is divided by that font's single line height.
    /// </summary>
    private void ResolveFontRelativeLineHeights() {
        // Read every font before writing any spacing: a write changes the tree, and the next read would rebuild the
        // story index, so interleaving them grows with the square of the paragraph count.
        var resolved = new List<(WordParagraph Paragraph, double Multiple)>(_fontRelativeLineHeights.Count);
        foreach (WordParagraph paragraph in _fontRelativeLineHeights) {
            if (paragraph.LineSpacing?.MultipleValue is not double cssMultiple) continue;
            double ratio = WordLineHeight.GetSingleLineRatio(WordLineHeight.GetParagraphFontFamily(paragraph));
            resolved.Add((paragraph, Math.Round(cssMultiple * 240D / ratio, MidpointRounding.AwayFromZero) / 240D));
        }
        foreach ((WordParagraph paragraph, double multiple) in resolved) {
            paragraph.LineSpacing = WordLineSpacing.Multiple(multiple);
        }
        _fontRelativeLineHeights.Clear();
        _fontRelativeLineHeightNodes.Clear();
    }
}
