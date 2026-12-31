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
            InheritedFont font = ResolveFont(tag, computed, parent, options);
            if (element.NamespaceUri == "http://www.w3.org/2000/svg") font = ApplySvgAttributes(element, computed, font, parent);
            visibility = ResolveDefaultFontVisibility(element, computed, visibility, disclosures, layoutOnly: true);
            var opened = new FontAncestor(element, index++, font, visibility) {
                BlockText = ResolveBlockTextStyles(element, tag, computed, font, ancestor?.BlockText, styles, options)
            };
            ancestors.Push(opened);
            // Hidden and transparent text still takes its own width.
            if (visibility.Blocked) continue;
            if (IsTextControl(element) || HasDirectDefaultFontText(element, computed, disclosures)
                || element.NamespaceUri != "http://www.w3.org/1999/xhtml"
                    && element.ChildNodes.OfType<IText>().Any(text => !string.IsNullOrWhiteSpace(text.Data))
                // A space inside an inline element, or preserved white space, is measured in its own style.
                || (IsInline(element, computed) || computed.GetValue("white-space").Trim().StartsWith("pre", StringComparison.OrdinalIgnoreCase))
                    && element.ChildNodes.OfType<IText>().Any(text => text.Data.Length > 0)) {
                RequestText(font, computed, opened.BlockText);
            } else if (HtmlRenderStyleResolver.UsesCharacterUnit(computed)) {
                Request(font.Families, font.Descriptor);
            }
            foreach (HtmlPseudoElementKind kind in Pseudos) {
                if (kind is HtmlPseudoElementKind.FirstLetter or HtmlPseudoElementKind.FirstLine) continue;
                if (!styles.TryGetPseudoStyle(element, kind, out HtmlComputedStyle pseudo)
                    || pseudo.GetValue("display").Trim().Equals("none", StringComparison.OrdinalIgnoreCase)
                    || !TryGetDefaultPseudoRequest(element, kind, pseudo, out _)) continue;
                InheritedFont generated = ResolveFont(string.Empty, pseudo, font, options);
                BlockTextStyles? block = kind is HtmlPseudoElementKind.Before or HtmlPseudoElementKind.After ? opened.BlockText : null;
                RequestText(generated, pseudo, block == null ? null : InheritBlockTextStyles(string.Empty, pseudo, block, options));
            }
        }
        if (pageRules != null && document.DocumentElement is IElement root
            && styles.Elements.TryGetValue(root, out HtmlComputedStyle? rootStyle)) {
            foreach ((string families, OfficeFontFaceDescriptor descriptor) in pageRules.EnumerateMarginFontRequests(
                rootStyle, styles, options, cancellationToken, requireGeneratedContent: true)) Request(families, descriptor);
        }
        return requests;

        // Text in a block's first line or first letter also needs the style it has there.
        void RequestText(InheritedFont font, HtmlComputedStyle style, BlockTextStyles? block) {
            Request(font.Families, font.Descriptor);
            if (block?.FirstLineFont is { } line) Request(line.Families, line.Descriptor);
            if (block?.FirstLetter == null) return;
            // The letter inherits from the text it starts, as in layout.
            InheritedFont letter = ResolveFont(string.Empty, block.FirstLetter.InheritFrom(block.FirstLine ?? style), block.FirstLineFont ?? font, options);
            Request(letter.Families, letter.Descriptor);
        }

        void Request(string families, OfficeFontFaceDescriptor descriptor) {
            if (!seen.Add((families, descriptor))) return;
            foreach (string family in OfficeFontFamilyParser.Parse(families)) {
                if (requests.TryGetValue(family, out List<OfficeFontFaceDescriptor>? styled) && styled.Count < maximumRequestsPerFamily
                    && listed.Add((family.ToLowerInvariant(), descriptor))) styled.Add(descriptor);
            }
        }
    }

    private static InheritedFont ResolveFont(string tag, HtmlComputedStyle style, InheritedFont inherited, HtmlRenderOptions options) {
        string fallback = tag.Length > 0 && HtmlRenderStyleResolver.UsesDocumentMonospaceFamily(tag, options)
            ? HtmlRenderStyleResolver.ResolveInitialFontFamily(tag, options) : inherited.Families;
        return new InheritedFont(tag.Length == 0
                ? HtmlRenderStyleResolver.ResolveFontFamily(tag, style, fallback, options.DefaultFontFamily)
                : HtmlRenderStyleResolver.ResolveElementFontFamily(tag, style, fallback, options),
            HtmlRenderStyleResolver.ResolveFontFaceDescriptor(tag, style, inherited.Descriptor));
    }

    private static BlockTextStyles InheritBlockTextStyles(string tag, HtmlComputedStyle style, BlockTextStyles block, HtmlRenderOptions options) {
        if (block.FirstLine == null) return block;
        HtmlComputedStyle line = style.InheritFrom(block.FirstLine);
        return new BlockTextStyles { FirstLetter = block.FirstLetter, FirstLine = line, FirstLineFont = ResolveFont(tag, line, block.FirstLineFont!, options) };
    }

    // A block starts its own first letter and first line. Inline elements inherit from ::first-line there.
    private static BlockTextStyles? ResolveBlockTextStyles(IElement element, string tag, HtmlComputedStyle computed, InheritedFont font,
        BlockTextStyles? parent, HtmlComputedStyleSet styles, HtmlRenderOptions options) {
        if (IsInline(element, computed)) {
            return parent == null ? null : InheritBlockTextStyles(tag, computed, parent, options);
        }
        bool hasLetter = styles.TryGetPseudoStyle(element, HtmlPseudoElementKind.FirstLetter, out HtmlComputedStyle letter);
        bool hasLine = styles.TryGetPseudoStyle(element, HtmlPseudoElementKind.FirstLine, out HtmlComputedStyle firstLine);
        if (!hasLetter && !hasLine) return null;
        return new BlockTextStyles {
            FirstLetter = hasLetter ? letter : null,
            FirstLine = hasLine ? firstLine : null,
            FirstLineFont = hasLine ? ResolveFont(string.Empty, firstLine, font, options) : null
        };
    }

    private static bool IsInline(IElement element, HtmlComputedStyle computed) {
        string display = computed.GetValue("display").Trim().ToLowerInvariant();
        return (display.Length == 0 ? HtmlElementDisplay.GetDefaultValue(element) : display) is "inline" or "contents";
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
