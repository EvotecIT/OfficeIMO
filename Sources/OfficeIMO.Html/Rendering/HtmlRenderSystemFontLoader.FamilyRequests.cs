using AngleSharp.Dom;
using AngleSharp.Html.Dom;
using OfficeIMO.Drawing;

namespace OfficeIMO.Html;

internal static partial class HtmlRenderSystemFontLoader {
    /// <summary>
    /// Lists the distinct styles in which the document's text asks for each of the given families, in document
    /// order and up to a limit for each family. Every family of a list counts, because a
    /// later one can supply glyphs an earlier one lacks.
    /// </summary>
    internal static Dictionary<string, List<OfficeFontFaceDescriptor>> CollectFamilyRequests(IHtmlDocument document,
        HtmlComputedStyleSet styles, HtmlRenderOptions options, HtmlCssPageRuleSet? pageRules,
        IEnumerable<string> familyNames, int maximumRequestsPerFamily, CancellationToken cancellationToken) {
        var requests = new Dictionary<string, List<OfficeFontFaceDescriptor>>(StringComparer.OrdinalIgnoreCase);
        foreach (string family in familyNames) requests[family] = new List<OfficeFontFaceDescriptor>();
        var listed = new HashSet<(string Family, OfficeFontFaceDescriptor Descriptor)>();
        var seen = new HashSet<(string Families, OfficeFontFaceDescriptor Descriptor)>();
        var ancestors = new Stack<FontAncestor>();
        var initialFont = new InheritedFont(options.DefaultFontFamily, OfficeFontFaceDescriptor.Regular);
        var disclosures = new HtmlDisclosureState();
        int index = 0;
        foreach (IElement element in document.QuerySelectorAll("*")) {
            cancellationToken.ThrowIfCancellationRequested();
            IElement? parentElement = element.ParentElement;
            while (ancestors.Count > 0 && !ReferenceEquals(ancestors.Peek().Element, parentElement)) ancestors.Pop();
            FontAncestor? ancestor = ancestors.Count > 0 ? ancestors.Peek() : null;
            InheritedFont parent = ancestor?.Font ?? initialFont;
            DefaultFontVisibility visibility = ancestor?.Visibility ?? DefaultFontVisibility.Visible;
            if (!styles.Elements.TryGetValue(element, out HtmlComputedStyle? computed)) {
                ancestors.Push(new FontAncestor(element, index++, parent, visibility));
                continue;
            }
            string tag = element.TagName.ToLowerInvariant();
            string fallback = HtmlRenderStyleResolver.UsesDocumentMonospaceFamily(tag, options)
                ? HtmlRenderStyleResolver.ResolveInitialFontFamily(tag, options) : parent.Families;
            var font = new InheritedFont(HtmlRenderStyleResolver.ResolveElementFontFamily(tag, computed, fallback, options),
                HtmlRenderStyleResolver.ResolveFontFaceDescriptor(tag, computed, parent.Descriptor));
            if (element.NamespaceUri == "http://www.w3.org/2000/svg") font = ApplySvgAttributes(element, computed, font, parent);
            visibility = ResolveDefaultFontVisibility(element, computed, visibility, disclosures, layoutOnly: true);
            ancestors.Push(new FontAncestor(element, index++, font, visibility));
            // Hidden and transparent text still takes its own width.
            if (visibility.Blocked) continue;
            if (IsTextControl(element) || HasDirectDefaultFontText(element, computed, disclosures)
                || element.NamespaceUri != "http://www.w3.org/1999/xhtml"
                    && element.ChildNodes.OfType<IText>().Any(text => !string.IsNullOrWhiteSpace(text.Data))) {
                Request(font.Families, font.Descriptor);
            }
            foreach (HtmlPseudoElementKind kind in Pseudos) {
                if (!styles.TryGetPseudoStyle(element, kind, out HtmlComputedStyle pseudo)
                    || pseudo.GetValue("display").Trim().Equals("none", StringComparison.OrdinalIgnoreCase)
                    || !TryGetDefaultPseudoRequest(element, kind, pseudo, out _)) continue;
                Request(HtmlRenderStyleResolver.ResolveFontFamily(string.Empty, pseudo, font.Families, options.DefaultFontFamily),
                    HtmlRenderStyleResolver.ResolveFontFaceDescriptor(string.Empty, pseudo, font.Descriptor));
            }
        }
        if (pageRules != null && document.DocumentElement is IElement root
            && styles.Elements.TryGetValue(root, out HtmlComputedStyle? rootStyle)) {
            foreach ((string families, OfficeFontFaceDescriptor descriptor) in pageRules.EnumerateMarginFontRequests(
                rootStyle, styles, options, cancellationToken, requireGeneratedContent: true)) Request(families, descriptor);
        }
        return requests;

        void Request(string families, OfficeFontFaceDescriptor descriptor) {
            if (!seen.Add((families, descriptor))) return;
            foreach (string family in OfficeFontFamilyParser.Parse(families)) {
                if (requests.TryGetValue(family, out List<OfficeFontFaceDescriptor>? styled) && styled.Count < maximumRequestsPerFamily
                    && listed.Add((family.ToLowerInvariant(), descriptor))) styled.Add(descriptor);
            }
        }
    }

    // Controls draw values, placeholders, option labels and default captions that are not text nodes.
    private static bool IsTextControl(IElement element) => element.LocalName is "select" or "textarea"
        || element.LocalName == "input" && element.GetAttribute("type")?.Trim().ToLowerInvariant() is not ("checkbox" or "radio" or "range" or "color");

    // SVG font attributes style an element and its descendants unless CSS declares the property.
    private static InheritedFont ApplySvgAttributes(IElement element, HtmlComputedStyle computed, InheritedFont font, InheritedFont parent) {
        string? Attribute(string name) => IsUndeclared(name) ? element.GetAttribute(name) ?? string.Empty : null;
        bool IsUndeclared(string name) => computed.GetValue(name).Length == 0 || computed.IsImplicitlyInheritedValue(name);

        string families = Attribute("font-family") is not { } family ? font.Families
            : string.IsNullOrWhiteSpace(family) ? parent.Families : family;
        int weight = Attribute("font-weight") is not { } weightValue ? font.Descriptor.Weight
            : OfficeFontFaceCssParser.TryWeight(weightValue, parent.Descriptor.Weight, out int parsedWeight) ? parsedWeight : parent.Descriptor.Weight;
        double stretch = Attribute("font-stretch") is not { } stretchValue ? font.Descriptor.StretchPercent
            : OfficeFontFaceCssParser.TryStretch(stretchValue, parent.Descriptor.StretchPercent, out double parsedStretch) ? parsedStretch
            : parent.Descriptor.StretchPercent;
        OfficeFontSlant slant = font.Descriptor.Slant;
        double angle = font.Descriptor.ObliqueAngleDegrees;
        if (Attribute("font-style") is { } style && !OfficeFontFaceCssParser.TrySlant(style, parent.Descriptor, out slant, out angle)) {
            slant = parent.Descriptor.Slant;
            angle = parent.Descriptor.ObliqueAngleDegrees;
        }
        return new InheritedFont(families, new OfficeFontFaceDescriptor(weight, stretch, slant, angle));
    }
}
