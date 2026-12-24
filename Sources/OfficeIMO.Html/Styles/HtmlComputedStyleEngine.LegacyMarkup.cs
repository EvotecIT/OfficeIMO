using AngleSharp.Dom;
using OfficeIMO.Drawing;

namespace OfficeIMO.Html;

public static partial class HtmlComputedStyleEngine {
    /// <summary>True for a page a browser renders in quirks mode: HTML markup without a standards doctype.</summary>
    internal static bool UsesQuirksRendering(IDocument? document) =>
        document?.CompatMode == "BackCompat" && document.DocumentElement?.HasAttribute("xmlns") != true;

    /// <summary>
    /// Adds the inherited values that obsolete markup and quirks mode set below author CSS: font attributes,
    /// body text color, nowrap cells, and the text properties that a quirks-mode table does not inherit.
    /// Rendering is the only consumer. The editable conversions read these attributes themselves and treat inherited
    /// typography as authored, so they compute styles without these hints.
    /// </summary>
    private static void ApplyLegacyMarkupHints(
        IElement element,
        IReadOnlyDictionary<string, string>? parentProperties,
        IDictionary<string, CascadedProperty> properties,
        HtmlCssProcessingBudget budget) {
        if (!string.Equals(element.NamespaceUri, "http://www.w3.org/1999/xhtml", StringComparison.Ordinal)) return;
        switch (element.LocalName) {
            case "table":
                if (!UsesQuirksRendering(element.Owner)) return;
                Add("font-size", "medium");
                Add("font-weight", "normal");
                Add("font-style", "normal");
                Add("font-variant", "normal");
                Add("line-height", "normal");
                Add("white-space", "normal");
                Add("text-align", "start");
                return;
            case "font":
                if (HtmlLegacyAttributes.TryColor(element.GetAttribute("color"), out OfficeColor color)) Add("color", Format(color));
                string? face = element.GetAttribute("face");
                if (!string.IsNullOrWhiteSpace(face)) Add("font-family", face!);
                string? size = HtmlLegacyAttributes.FontSizeKeyword(element.GetAttribute("size"));
                if (size != null) Add("font-size", size);
                return;
            case "body":
                if (HtmlLegacyAttributes.TryColor(element.GetAttribute("text"), out OfficeColor text)) Add("color", Format(text));
                return;
            case "td":
            case "th":
                // In quirks mode a width in pixels lets the text of a nowrap cell wrap.
                if (element.HasAttribute("nowrap") && !(UsesQuirksRendering(element.Owner)
                    && element.GetAttribute("width")?.IndexOf('%') < 0
                    && HtmlLegacyAttributes.TryPixels(element.GetAttribute("width"), out double width) && width > 0D)) Add("white-space", "nowrap");
                return;
        }

        void Add(string name, string value) {
            budget.RecordDeclaration();
            ApplyDeclaration(properties, parentProperties, name, value, false,
                Specificity.PresentationalHint, -1, layerOrder: PresentationalHintLayerOrder,
                source: OfficeIMO.Html.Css.HtmlCssCascadeSourceKind.PresentationalHint,
                enforceResolutionLimits: budget.HasDeclarationLimit);
        }

        static string Format(OfficeColor color) => "rgb(" + color.R + "," + color.G + "," + color.B + ")";
    }

    /// <summary>Quotation marks that browsers generate around a q element, below every author rule.</summary>
    private static IEnumerable<StyleRule> CreateQuotationRules() {
        foreach ((string selector, string content) in new[] { ("q::before", "open-quote"), ("q::after", "close-quote") }) {
            yield return new StyleRule(selector, new Specificity(0, 0, 1), -1,
                new Dictionary<string, StyleDeclaration> { ["content"] = new StyleDeclaration("content", content, false) },
                PresentationalHintLayerOrder);
        }
    }
}
