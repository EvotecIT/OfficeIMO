using AngleSharp.Css.Parser;
using AngleSharp.Dom;
using AngleSharp.Html.Dom;
using OfficeIMO.Core.Internal;
using System.Globalization;

namespace OfficeIMO.Html;

/// <summary>
/// Lightweight computed-style helper for OfficeIMO conversion diagnostics and contract tests.
/// </summary>
public static partial class HtmlComputedStyleEngine {
    private static readonly HashSet<string> InheritedProperties = new HashSet<string>(StringComparer.OrdinalIgnoreCase) {
        "caption-side",
        "border-collapse",
        "border-spacing",
        "color",
        "direction",
        "empty-cells",
        "font-family",
        "font-size",
        "font-stretch",
        "font-style",
        "font-variant",
        "font-variant-caps",
        "font-variant-east-asian",
        "font-variant-ligatures",
        "font-variant-numeric",
        "font-feature-settings",
        "font-kerning",
        "font-palette",
        "font-synthesis-weight",
        "font-synthesis-style",
        "font-weight",
        "fill",
        "fill-opacity",
        "fill-rule",
        "hyphens",
        "hyphenate-character",
        "hyphenate-limit-chars",
        "hyphenate-limit-last",
        "hyphenate-limit-lines",
        "hyphenate-limit-zone",
        "image-orientation",
        "image-resolution",
        "line-height",
        "overflow-wrap",
        "word-wrap",
        "letter-spacing",
        "list-style",
        "list-style-image",
        "list-style-position",
        "list-style-type",
        "tab-size",
        "orphans",
        "page",
        "pointer-events",
        "quotes",
        "text-align",
        "text-align-last",
        "text-justify",
        "text-indent",
        "text-shadow",
        "text-underline-offset",
        "text-underline-position",
        "text-decoration-skip-ink",
        "text-transform",
        "visibility",
        "widows",
        "white-space",
        "white-space-collapse",
        "text-wrap",
        "text-wrap-mode",
        "text-wrap-style",
        "word-spacing",
        "writing-mode",
        "text-orientation",
        "ruby-position",
        "ruby-align",
        "stroke",
        "stroke-width",
        "stroke-opacity",
        "stroke-dasharray",
        "stroke-dashoffset",
        "stroke-linecap",
        "stroke-linejoin",
        "stroke-miterlimit",
        "marker-start",
        "marker-mid",
        "marker-end",
        "text-anchor",
        "dominant-baseline",
        "color-scheme",
        "paint-order",
        "text-emphasis-style",
        "text-emphasis-color",
        "text-emphasis-position",
        "-webkit-text-fill-color",
        "-webkit-text-stroke-width",
        "-webkit-text-stroke-color"
    };

    internal static IReadOnlyCollection<string> SupportedPropertyNames => SupportedProperties;

    private static readonly HashSet<string> SupportedProperties = new HashSet<string>(StringComparer.OrdinalIgnoreCase) {
        "all",
        "-webkit-text-fill-color",
        "-webkit-text-stroke",
        "-webkit-text-stroke-color",
        "-webkit-text-stroke-width",
        "backface-visibility",
        "background-blend-mode",
        "color-scheme",
        "corner-shape",
        "corner-top-left-shape",
        "corner-top-right-shape",
        "corner-bottom-right-shape",
        "corner-bottom-left-shape",
        "initial-letter",
        "isolation",
        "mask-clip",
        "mask-composite",
        "mask-image",
        "mask-mode",
        "mask-origin",
        "mask-position",
        "mask-repeat",
        "mask-size",
        "paint-order",
        "perspective",
        "perspective-origin",
        "rotate",
        "shape-outside",
        "text-emphasis",
        "text-emphasis-color",
        "text-emphasis-position",
        "text-emphasis-style",
        "transform-style",
        "translate",
        "border-image",
        "border-image-source",
        "background",
        "background-attachment",
        "background-clip",
        "background-color",
        "background-image",
        "background-origin",
        "background-position",
        "background-repeat",
        "background-size",
        "align-content",
        "align-items",
        "align-self",
        "animation",
        "animation-name",
        "aspect-ratio",
        "bottom",
        "bookmark-label",
        "bookmark-level",
        "bookmark-state",
        "box-decoration-break",
        "box-shadow",
        "border",
        "border-bottom",
        "border-bottom-color",
        "border-bottom-style",
        "border-bottom-width",
        "border-collapse",
        "border-spacing",
        "border-color",
        "border-left",
        "border-left-color",
        "border-left-style",
        "border-left-width",
        "border-right",
        "border-right-color",
        "border-right-style",
        "border-right-width",
        "border-radius",
        "border-style",
        "border-top",
        "border-top-color",
        "border-top-left-radius",
        "border-top-right-radius",
        "border-top-style",
        "border-top-width",
        "border-bottom-left-radius",
        "border-bottom-right-radius",
        "border-width",
        "box-sizing",
        "break-after",
        "break-before",
        "break-inside",
        "caption-side",
        "clear",
        "clip",
        "clip-path",
        "color",
        "column-gap",
        "column-count",
        "column-fill",
        "column-rule",
        "column-rule-color",
        "column-rule-style",
        "column-rule-width",
        "column-span",
        "column-width",
        "columns",
        "contain",
        "content",
        "container",
        "container-name",
        "container-type",
        "counter-increment",
        "counter-reset",
        "counter-set",
        "cursor",
        "unicode-bidi",
        "direction",
        "empty-cells",
        "display",
        "font",
        "font-family",
        "font-size",
        "font-stretch",
        "font-style",
        "font-variant",
        "font-variant-caps",
        "font-variant-east-asian",
        "font-variant-ligatures",
        "font-variant-numeric",
        "font-feature-settings",
        "font-kerning",
        "font-palette",
        "font-synthesis",
        "font-synthesis-weight",
        "font-synthesis-style",
        "font-weight",
        "fill",
        "fill-opacity",
        "fill-rule",
        "flex",
        "flex-basis",
        "flex-direction",
        "flex-flow",
        "flex-grow",
        "flex-shrink",
        "flex-wrap",
        "filter",
        "float",
        "float-reference",
        "gap",
        "grid",
        "grid-area",
        "grid-auto-columns",
        "grid-auto-flow",
        "grid-auto-rows",
        "grid-column",
        "grid-column-gap",
        "grid-column-end",
        "grid-column-start",
        "grid-gap",
        "grid-row",
        "grid-row-gap",
        "grid-row-end",
        "grid-row-start",
        "grid-template",
        "grid-template-columns",
        "grid-template-areas",
        "grid-template-rows",
        "height",
        "hyphens",
        "hyphenate-character",
        "hyphenate-limit-chars",
        "hyphenate-limit-last",
        "hyphenate-limit-lines",
        "hyphenate-limit-zone",
        "image-orientation",
        "image-resolution",
        "left",
        "letter-spacing",
        "line-height",
        "marker-start",
        "marker-mid",
        "marker-end",
        "mask",
        "mix-blend-mode",
        "list-style",
        "list-style-image",
        "list-style-position",
        "list-style-type",
        "justify-content",
        "justify-items",
        "justify-self",
        "margin",
        "margin-bottom",
        "margin-block",
        "margin-block-end",
        "margin-block-start",
        "margin-inline",
        "margin-inline-end",
        "margin-inline-start",
        "margin-left",
        "margin-right",
        "margin-top",
        "max-height",
        "max-width",
        "min-height",
        "min-width",
        "object-fit",
        "object-position",
        "opacity",
        "order",
        "orphans",
        "outline-color",
        "outline",
        "outline-offset",
        "outline-style",
        "outline-width",
        "overflow",
        "overflow-clip-margin",
        "overflow-x",
        "overflow-y",
        "overflow-wrap",
        "word-wrap",
        "page",
        "page-break-after",
        "page-break-before",
        "page-break-inside",
        "pointer-events",
        "padding",
        "padding-bottom",
        "padding-block",
        "padding-block-end",
        "padding-block-start",
        "padding-inline",
        "padding-inline-end",
        "padding-inline-start",
        "padding-left",
        "padding-right",
        "padding-top",
        "position",
        "quotes",
        "place-content",
        "place-items",
        "place-self",
        "right",
        "row-gap",
        "string-set",
        "tab-size",
        "text-align",
        "text-align-last",
        "text-justify",
        "text-indent",
        "text-decoration",
        "text-decoration-line",
        "text-decoration-color",
        "text-decoration-style",
        "text-decoration-thickness",
        "text-underline-offset",
        "text-underline-position",
        "text-decoration-skip-ink",
        "text-overflow",
        "text-shadow",
        "text-transform",
        "table-layout",
        "stroke",
        "stroke-width",
        "stroke-opacity",
        "stroke-dasharray",
        "stroke-dashoffset",
        "stroke-linecap",
        "stroke-linejoin",
        "stroke-miterlimit",
        "text-anchor",
        "dominant-baseline",
        "alignment-baseline",
        "baseline-shift",
        "transform",
        "transform-origin",
        "scale",
        "top",
        "inset",
        "inset-block",
        "inset-block-end",
        "inset-block-start",
        "inset-inline",
        "inset-inline-end",
        "inset-inline-start",
        "block-size",
        "inline-size",
        "min-block-size",
        "min-inline-size",
        "max-block-size",
        "max-inline-size",
        "border-block",
        "border-block-color",
        "border-block-end",
        "border-block-end-color",
        "border-block-end-style",
        "border-block-end-width",
        "border-block-start",
        "border-block-start-color",
        "border-block-start-style",
        "border-block-start-width",
        "border-block-style",
        "border-block-width",
        "border-inline",
        "border-inline-color",
        "border-inline-end",
        "border-inline-end-color",
        "border-inline-end-style",
        "border-inline-end-width",
        "border-inline-start",
        "border-inline-start-color",
        "border-inline-start-style",
        "border-inline-start-width",
        "border-inline-style",
        "border-inline-width",
        "border-end-end-radius",
        "border-end-start-radius",
        "border-start-end-radius",
        "border-start-start-radius",
        "vertical-align",
        "visibility",
        "white-space",
        "white-space-collapse",
        "text-wrap",
        "text-wrap-mode",
        "text-wrap-style",
        "width",
        "widows",
        "word-break",
        "word-spacing",
        "writing-mode",
        "text-orientation",
        "ruby-position",
        "ruby-align",
        "line-clamp",
        "-webkit-line-clamp",
        "-webkit-box-orient",
        "-officeimo-pdf-tag-type",
        "z-index"
    };

    /// <summary>
    /// Computes styles for every element in the supplied document using style tags and inline style attributes.
    /// </summary>
    internal static IReadOnlyDictionary<IElement, HtmlComputedStyle> Compute(IHtmlDocument document, HtmlCssMediaContext mediaContext = HtmlCssMediaContext.Screen) {
        return ComputeStyleSet(document, MediaEnvironment.CreateDefault(mediaContext), false, false, limits: null).Elements;
    }

    internal static IReadOnlyDictionary<IElement, HtmlComputedStyle> Compute(
        IHtmlDocument document,
        HtmlCssMediaContext mediaContext,
        HtmlConversionLimits limits) =>
        ComputeStyleSet(document, MediaEnvironment.CreateDefault(mediaContext), false, false, limits).Elements;

    internal static IReadOnlyDictionary<IElement, HtmlComputedStyle> Compute(
        IHtmlDocument document,
        HtmlResourcePipelineOptions options) {
        MediaEnvironment environment = options.MediaWidth.HasValue && options.MediaHeight.HasValue
            ? new MediaEnvironment(options.MediaContext, options.MediaWidth.Value, options.MediaHeight.Value, options.MediaFeatures)
            : MediaEnvironment.CreateDefault(options.MediaContext, options.MediaFeatures);
        return ComputeStyleSet(document, environment, false, false, options.Limits).Elements;
    }

    internal static HtmlComputedStyleSet ComputeWithPseudoElements(
        IHtmlDocument document,
        HtmlCssMediaContext mediaContext,
        HtmlConversionLimits limits) =>
        ComputeStyleSet(document, MediaEnvironment.CreateDefault(mediaContext), true, false, limits);

    internal static HtmlComputedStyleSet ComputeForProvenance(
        IHtmlDocument document,
        HtmlResourcePipelineOptions options) {
        MediaEnvironment environment = options.MediaWidth.HasValue && options.MediaHeight.HasValue
            ? new MediaEnvironment(options.MediaContext, options.MediaWidth.Value, options.MediaHeight.Value, options.MediaFeatures)
            : MediaEnvironment.CreateDefault(options.MediaContext, options.MediaFeatures);
        return ComputeStyleSet(document, environment, true, false, options.Limits);
    }

    internal static HtmlComputedStyleSet ComputeForContentSafety(
        IHtmlDocument document,
        HtmlConversionLimits? limits = null) =>
        ComputeStyleSet(document, MediaEnvironment.CreateDefault(HtmlCssMediaContext.Screen), true, false, limits);

    internal static HtmlComputedStyleSet ComputeForRendering(IHtmlDocument document, HtmlRenderOptions options, HtmlConversionLimits limits) =>
        ComputeStyleSet(
            document,
            new MediaEnvironment(
                options.MediaContext,
                options.CssMediaWidth,
                options.CssMediaHeight,
                options.MediaFeatures,
                HtmlRenderingFontDefaults.ForRendering(options, document.CompatMode == "BackCompat"),
                options.ContainerInlineSizes,
                includesLegacyMarkup: !options.OmitLegacyMarkupHints),
            true,
            false,
            limits,
            options.StylesheetSyntaxCache);

    private static HtmlComputedStyleSet ComputeStyleSet(
        IHtmlDocument document,
        MediaEnvironment environment,
        bool includePseudoElements,
        bool includeCascadeTraces,
        HtmlConversionLimits? limits,
        StylesheetSyntaxCache? syntaxCache = null) {
        ArgumentNullException.ThrowIfNull(document);

        var presence = new DocumentSelectorPresence(document);
        var budget = new HtmlCssProcessingBudget(limits, MatchProviderSelectorFragment, presence.CanMatch);
        if (presence.HasShadowTrees) budget.SeparateShadowTrees();
        IReadOnlyDictionary<string, CustomPropertyRegistration> customPropertyRegistrations =
            ParseCustomPropertyRegistrations(document, environment, budget);
        budget.ValidateRegistrationFanout(customPropertyRegistrations.Count, document.QuerySelectorAll("*").Length);
        IReadOnlyList<StyleRule> rules = ParseStyleRules(document, environment, budget, syntaxCache);
        var ruleIndex = new StyleRuleIndex(rules, UsesQuirksIdClassMatching(document), customPropertyRegistrations);
        var computed = new OfficeIMO.Core.Internal.OfficeSegmentedDictionary<IElement, HtmlComputedStyle>();
        var pseudoElements = new Dictionary<IElement, HtmlPseudoElementStylePair>();
        IElement? root = document.DocumentElement ?? document.Body;
        if (root != null) {
            ComputeElement(root, null, ruleIndex, computed, pseudoElements, includePseudoElements, includeCascadeTraces,
                budget, environment, environment.Width, environment.Height, Array.Empty<ContainerQueryContext>());
        }

        budget.ReleaseSelectorElements();
        return new HtmlComputedStyleSet(computed, pseudoElements, environment.FontDefaults, customPropertyRegistrations, budget);
    }

    /// <summary>
    /// Creates a compact summary from computed style results.
    /// </summary>
    public static HtmlComputedStyleSummary Summarize(IReadOnlyDictionary<Dom.HtmlElement, HtmlComputedStyle> styles) =>
        SummarizeValues((styles ?? throw new ArgumentNullException(nameof(styles))).Values, styles.Count);

    internal static HtmlComputedStyleSummary Summarize(IReadOnlyDictionary<IElement, HtmlComputedStyle> styles) =>
        SummarizeValues((styles ?? throw new ArgumentNullException(nameof(styles))).Values, styles.Count);

    private static HtmlComputedStyleSummary SummarizeValues(IEnumerable<HtmlComputedStyle> styles, int count) {

        var propertyNames = new List<string>();
        var fontFamilies = new List<string>();
        var colorValues = new List<string>();
        int styledElementCount = 0;
        int hiddenElementCount = 0;
        foreach (HtmlComputedStyle style in styles) {
            if (style.Properties.Count > 0) {
                styledElementCount++;
            }

            if (IsEffectivelyHidden(style)) {
                hiddenElementCount++;
            }

            foreach (KeyValuePair<string, string> pair in style.Properties) {
                propertyNames.Add(pair.Key);
                if (string.Equals(pair.Key, "font-family", StringComparison.OrdinalIgnoreCase)) {
                    fontFamilies.Add(pair.Value);
                }

                if (IsColorProperty(pair.Key)) {
                    colorValues.Add(pair.Value);
                }
            }
        }

        return new HtmlComputedStyleSummary(
            count,
            styledElementCount,
            hiddenElementCount,
            propertyNames,
            fontFamilies,
            colorValues);
    }

    private static void ComputeElementOnContinuationStack(
        IElement element,
        HtmlComputedStyle? parent,
        StyleRuleIndex rules,
        OfficeIMO.Core.Internal.OfficeSegmentedDictionary<IElement, HtmlComputedStyle> computed,
        IDictionary<IElement, HtmlPseudoElementStylePair> pseudoElements,
        bool includePseudoElements,
        bool includeCascadeTraces,
        HtmlCssProcessingBudget budget,
        MediaEnvironment environment,
        double containingWidth,
        double? containingHeight,
        IReadOnlyList<ContainerQueryContext> containerContexts) {
        // Style computation also serves the conversions that never reach layout.
        Func<bool> work = () => {
            ComputeElement(element, parent, rules, computed, pseudoElements, includePseudoElements, includeCascadeTraces,
                budget, environment, containingWidth, containingHeight, containerContexts);
            return true;
        };
        if (!OfficeExecutionStack.TryRun(work, OfficeExecutionStack.MinimumStackBytes, out _)) {
            throw new InsufficientExecutionStackException("HTML style computation exhausted the available stack.");
        }
    }

    private static void ComputeElement(
        IElement element,
        HtmlComputedStyle? parent,
        StyleRuleIndex rules,
        OfficeIMO.Core.Internal.OfficeSegmentedDictionary<IElement, HtmlComputedStyle> computed,
        IDictionary<IElement, HtmlPseudoElementStylePair> pseudoElements,
        bool includePseudoElements,
        bool includeCascadeTraces,
        HtmlCssProcessingBudget budget,
        MediaEnvironment environment,
        double containingWidth,
        double? containingHeight,
        IReadOnlyList<ContainerQueryContext> containerContexts) {
        if (!OfficeExecutionStack.HasRoom()) {
            ComputeElementOnContinuationStack(element, parent, rules, computed, pseudoElements, includePseudoElements,
                includeCascadeTraces, budget, environment, containingWidth, containingHeight, containerContexts);
            return;
        }
        IReadOnlyList<StyleRule> matchedRules = MatchElementRules(element, rules, budget, environment, containerContexts);
        SharedStyleKey? sharedKey = rules.StyleSharing.CreateKey(element, parent, matchedRules, includeCascadeTraces,
            containerContexts, containingWidth, containingHeight);
        HtmlComputedStyle style;
        // The key holds everything sizing reads too, so equal elements resolve to the same sizes and can keep one style.
        // Only a measured container width belongs to a single element.
        bool ownsStyle = environment.ContainerInlineSizes != null;
        if (sharedKey != null && rules.StyleSharing.TryGet(sharedKey, out HtmlComputedStyle shared)) {
            style = ownsStyle ? shared.CreateElementSnapshot() : shared;
        } else {
            style = CascadeElement(element, parent, matchedRules, rules, includeCascadeTraces, budget, environment);
            if (sharedKey != null) rules.StyleSharing.Add(sharedKey, ownsStyle ? style.CreateElementSnapshot() : style);
        }
        computed[element] = style;
        ApplyElementSizing(element, style, rules, computed, pseudoElements, includePseudoElements, includeCascadeTraces,
            budget, environment, containingWidth, containingHeight, containerContexts);
    }

    /// <summary>Returns the element rules that match, in cascade order, charging the selector budget as it goes.</summary>
    private static IReadOnlyList<StyleRule> MatchElementRules(IElement element, StyleRuleIndex rules,
        HtmlCssProcessingBudget budget, MediaEnvironment environment, IReadOnlyList<ContainerQueryContext> containerContexts) {
        List<StyleRule>? matched = null;
        string? tree = element.GetAttribute(HtmlShadowScope.TreeAttribute);
        foreach (StyleRule rule in rules.GetCandidates(element)) {
            if (!rule.AppliesInTree(tree)) continue;
            if (!AreContainerConditionsApplicable(rule.ContainerConditions, containerContexts, environment,
                    budget.HasDeclarationLimit)) continue;
            // Owned matching accounts for each compound and DOM traversal itself. Retained
            // provider matching has no such callback, so count its candidate once here.
            if (rule.OwnedSelector == null) budget.RecordSelectorEvaluation();
            if (MatchesSelector(element, rule, budget)) (matched ??= new List<StyleRule>()).Add(rule);
        }
        return matched ?? (IReadOnlyList<StyleRule>)Array.Empty<StyleRule>();
    }

    private static HtmlComputedStyle CascadeElement(
        IElement element,
        HtmlComputedStyle? parent,
        IReadOnlyList<StyleRule> matchedRules,
        StyleRuleIndex rules,
        bool includeCascadeTraces,
        HtmlCssProcessingBudget budget,
        MediaEnvironment environment) {
        var properties = new Dictionary<string, CascadedProperty>(HtmlCssPropertyNameComparer.Instance);
        IReadOnlyDictionary<string, string>? parentProperties =
            GetParentPropertiesWithEffectiveDisplay(parent, element.ParentElement);

        if (element.NamespaceUri == "http://www.w3.org/1998/Math/MathML" && element.LocalName == "mi"
            && element.GetAttribute("mathvariant") == "normal") {
            properties["text-transform"] = new CascadedProperty("none", false,
                Specificity.PresentationalHint, -1, source: OfficeIMO.Html.Css.HtmlCssCascadeSourceKind.PresentationalHint);
        }
        if (element.LocalName == "ol" && element.NamespaceUri == "http://www.w3.org/1999/xhtml") {
            string? marker = element.GetAttribute("type") switch {
                "1" => "decimal",
                "A" => "upper-alpha",
                "a" => "lower-alpha",
                "I" => "upper-roman",
                "i" => "lower-roman",
                _ => null
            };
            if (marker != null)
                properties["list-style-type"] = new CascadedProperty(marker, false, Specificity.PresentationalHint, -1,
                    layerOrder: PresentationalHintLayerOrder,
                    source: OfficeIMO.Html.Css.HtmlCssCascadeSourceKind.PresentationalHint);
        }
        string? directionAttribute = element.GetAttribute("dir")?.Trim();
        bool hasExplicitDirection = string.Equals(directionAttribute, "ltr", StringComparison.OrdinalIgnoreCase)
            || string.Equals(directionAttribute, "rtl", StringComparison.OrdinalIgnoreCase);
        if (hasExplicitDirection) {
            properties["direction"] = new CascadedProperty(directionAttribute!.ToLowerInvariant(), false,
                Specificity.PresentationalHint, -1, layerOrder: PresentationalHintLayerOrder, source: OfficeIMO.Html.Css.HtmlCssCascadeSourceKind.PresentationalHint);
        } else if (string.Equals(directionAttribute, "auto", StringComparison.OrdinalIgnoreCase)
            || string.Equals(element.TagName, "bdi", StringComparison.OrdinalIgnoreCase) && string.IsNullOrEmpty(directionAttribute)) {
            OfficeIMO.Drawing.OfficeTextDirection resolvedDirection =
                OfficeIMO.Drawing.OfficeTextElements.ResolveBaseDirection(element.TextContent);
            properties["direction"] = new CascadedProperty(
                resolvedDirection == OfficeIMO.Drawing.OfficeTextDirection.RightToLeft ? "rtl" : "ltr",
                false,
                Specificity.PresentationalHint,
                -1,
                layerOrder: PresentationalHintLayerOrder, source: OfficeIMO.Html.Css.HtmlCssCascadeSourceKind.PresentationalHint);
        }
        // Text that keeps the direction around it needs no isolation, and its line stays plain text in the output.
        bool changesDirection = hasExplicitDirection && !string.Equals(directionAttribute,
            parent?.GetValue("direction") is { Length: > 0 } outer ? outer.Trim() : "ltr", StringComparison.OrdinalIgnoreCase);
        if (string.Equals(element.TagName, "bdi", StringComparison.OrdinalIgnoreCase)
            || (changesDirection || string.Equals(directionAttribute, "auto", StringComparison.OrdinalIgnoreCase))
                && !string.Equals(element.TagName, "bdo", StringComparison.OrdinalIgnoreCase)) {
            properties["unicode-bidi"] = new CascadedProperty("isolate", false, Specificity.PresentationalHint, -1,
                layerOrder: PresentationalHintLayerOrder, source: OfficeIMO.Html.Css.HtmlCssCascadeSourceKind.PresentationalHint);
        } else if (string.Equals(element.TagName, "bdo", StringComparison.OrdinalIgnoreCase)) {
            properties["unicode-bidi"] = new CascadedProperty("bidi-override", false, Specificity.PresentationalHint, -1,
                layerOrder: PresentationalHintLayerOrder, source: OfficeIMO.Html.Css.HtmlCssCascadeSourceKind.PresentationalHint);
        }

        ApplySvgTextAndPaintPresentationAttributes(element, parent?.Properties, properties, budget);
        if (environment.IncludesLegacyMarkup) ApplyLegacyMarkupHints(element, parentProperties, properties, budget);

        foreach (StyleRule rule in matchedRules) {
            foreach (var declaration in rule.Declarations) {
                if (declaration.Value.IsSupported) {
                    ApplyDeclaration(properties, parentProperties, declaration.Key, declaration.Value.Value,
                        declaration.Value.IsImportant, rule.Specificity, rule.Order, rule.LayerOrder,
                        valueAlreadyValidated: true, declarationOrder: declaration.Value.DeclarationOrder,
                        customPropertyRegistrations: rules.CustomPropertyRegistrations,
                        source: OfficeIMO.Html.Css.HtmlCssCascadeSourceKind.StyleRule,
                        selector: rule.Selector, layerName: rule.LayerName,
                        enforceResolutionLimits: budget.HasDeclarationLimit,
                        syntaxReuse: rules.DeclarationSyntaxReuse);
                }
            }
        }

        IReadOnlyList<IgnoredDeclaration>? inlineIgnored = ApplyInlineDeclarations(properties, parentProperties, element.GetAttribute("style"),
            rules.CustomPropertyRegistrations, budget, rules.DeclarationSyntaxReuse);
        IReadOnlyList<KeyValuePair<string, string>>? ignored = ResolveIgnoredDeclarations(matchedRules, inlineIgnored, properties);
        HtmlComputedStyle style = ResolveElementComputedStyle(element, properties, parentProperties, rules,
            environment, includeCascadeTraces, budget.HasDeclarationLimit);
        style.IgnoredDeclarations = ignored;
        return style;
    }

    private static void ApplyElementSizing(
        IElement element,
        HtmlComputedStyle style,
        StyleRuleIndex rules,
        OfficeIMO.Core.Internal.OfficeSegmentedDictionary<IElement, HtmlComputedStyle> computed,
        IDictionary<IElement, HtmlPseudoElementStylePair> pseudoElements,
        bool includePseudoElements,
        bool includeCascadeTraces,
        HtmlCssProcessingBudget budget,
        MediaEnvironment environment,
        double containingWidth,
        double? containingHeight,
        IReadOnlyList<ContainerQueryContext> containerContexts) {
        double initialFontSize = environment.FontDefaults?.Initial.Pixels ?? 16D;
        double inheritedFontSize = containerContexts.Count == 0 ? initialFontSize : containerContexts[containerContexts.Count - 1].FontSize;
        double rootFontSize = containerContexts.Count == 0 ? initialFontSize : containerContexts[0].RootFontSize;
        ResolveContainerUnitDimensions(containerContexts, out double containerUnitWidth, out double containerUnitHeight);
        HtmlFontSizeContext? inheritedFontContext = containerContexts.Count == 0
            ? environment.FontDefaults?.Initial
            : containerContexts[containerContexts.Count - 1].FontSizeContext;
        double elementFontSize = ResolveContainerFontSize(style, environment, inheritedFontSize, rootFontSize,
            containerUnitWidth, containerUnitHeight, element.LocalName, inheritedFontContext);
        style.ResolvedFontSizePoints = elementFontSize * 72D / 96D;
        if (containerContexts.Count == 0) rootFontSize = elementFontSize;
        (double elementWidth, double? elementHeight) = rules.ContainerGeometryReuse.Resolve(style,
            containingWidth, containingHeight, elementFontSize, rootFontSize, environment,
            containerUnitWidth, containerUnitHeight);
        if (environment.ContainerInlineSizes != null
            && environment.ContainerInlineSizes.TryGetValue(element, out double measuredWidth)) elementWidth = measuredWidth;
        if (ResolveContainerType(style) is not "normal") style.ContainerInlineSize = elementWidth;
        if (element.ChildElementCount == 0 && !rules.HasPseudoElementRules) return;
        IReadOnlyList<ContainerQueryContext> childContainerContexts = AddContainerContext(style, elementWidth, elementHeight, elementFontSize, inheritedFontSize, rootFontSize, containerContexts);
        if (includePseudoElements) ComputePseudoElementStyles(element, style, rules, pseudoElements, budget,
            childContainerContexts, environment, rules.CustomPropertyRegistrations, includeCascadeTraces);

        foreach (IElement child in element.Children) {
            ComputeElement(child, style, rules, computed, pseudoElements, includePseudoElements, includeCascadeTraces,
                budget, environment, elementWidth, elementHeight, childContainerContexts);
        }
    }

    private static void ComputePseudoElementStyles(
        IElement element,
        HtmlComputedStyle originatingStyle,
        StyleRuleIndex rules,
        IDictionary<IElement, HtmlPseudoElementStylePair> pseudoElements,
        HtmlCssProcessingBudget budget,
        IReadOnlyList<ContainerQueryContext> containerContexts,
        MediaEnvironment environment,
        IReadOnlyDictionary<string, CustomPropertyRegistration> customPropertyRegistrations,
        bool includeCascadeTraces) {
        if (!rules.HasPseudoElementRules) return;
        HtmlComputedStyle? before = ComputePseudoElementStyle(element, originatingStyle, rules.GetPseudoCandidates(element, HtmlPseudoElementKind.Before), HtmlPseudoElementKind.Before, budget, containerContexts, environment, customPropertyRegistrations, includeCascadeTraces);
        HtmlComputedStyle? after = ComputePseudoElementStyle(element, originatingStyle, rules.GetPseudoCandidates(element, HtmlPseudoElementKind.After), HtmlPseudoElementKind.After, budget, containerContexts, environment, customPropertyRegistrations, includeCascadeTraces);
        HtmlComputedStyle? marker = ComputePseudoElementStyle(element, originatingStyle, rules.GetPseudoCandidates(element, HtmlPseudoElementKind.Marker), HtmlPseudoElementKind.Marker, budget, containerContexts, environment, customPropertyRegistrations, includeCascadeTraces);
        HtmlComputedStyle? footnoteCall = ComputePseudoElementStyle(element, originatingStyle, rules.GetPseudoCandidates(element, HtmlPseudoElementKind.FootnoteCall), HtmlPseudoElementKind.FootnoteCall, budget, containerContexts, environment, customPropertyRegistrations, includeCascadeTraces);
        HtmlComputedStyle? footnoteMarker = ComputePseudoElementStyle(element, originatingStyle, rules.GetPseudoCandidates(element, HtmlPseudoElementKind.FootnoteMarker), HtmlPseudoElementKind.FootnoteMarker, budget, containerContexts, environment, customPropertyRegistrations, includeCascadeTraces);
        HtmlComputedStyle? firstLetter = ComputePseudoElementStyle(element, originatingStyle, rules.GetPseudoCandidates(element, HtmlPseudoElementKind.FirstLetter), HtmlPseudoElementKind.FirstLetter, budget, containerContexts, environment, customPropertyRegistrations, includeCascadeTraces);
        HtmlComputedStyle? firstLine = ComputePseudoElementStyle(element, originatingStyle, rules.GetPseudoCandidates(element, HtmlPseudoElementKind.FirstLine), HtmlPseudoElementKind.FirstLine, budget, containerContexts, environment, customPropertyRegistrations, includeCascadeTraces);
        HtmlComputedStyle? placeholder = element.LocalName.Equals("input", StringComparison.OrdinalIgnoreCase)
            || element.LocalName.Equals("textarea", StringComparison.OrdinalIgnoreCase)
            ? ComputePseudoElementStyle(element, originatingStyle, rules.GetPseudoCandidates(element, HtmlPseudoElementKind.Placeholder), HtmlPseudoElementKind.Placeholder, budget, containerContexts, environment, customPropertyRegistrations, includeCascadeTraces)
            : null;
        if (before == null && after == null && marker == null && footnoteCall == null && footnoteMarker == null
            && firstLetter == null && firstLine == null && placeholder == null) return;
        pseudoElements[element] = new HtmlPseudoElementStylePair {
            Before = before,
            After = after,
            Marker = marker,
            FootnoteCall = footnoteCall,
            FootnoteMarker = footnoteMarker,
            FirstLetter = firstLetter,
            FirstLine = firstLine,
            Placeholder = placeholder
        };
    }

    private static HtmlComputedStyle? ComputePseudoElementStyle(
        IElement element,
        HtmlComputedStyle originatingStyle,
        IReadOnlyList<StyleRule> candidateRules,
        HtmlPseudoElementKind kind,
        HtmlCssProcessingBudget budget,
        IReadOnlyList<ContainerQueryContext> containerContexts,
        MediaEnvironment environment,
        IReadOnlyDictionary<string, CustomPropertyRegistration> customPropertyRegistrations,
        bool includeCascadeTraces) {
        List<StyleRule>? matchedRules = null;
        string? tree = candidateRules.Count == 0 ? null : element.GetAttribute(HtmlShadowScope.TreeAttribute);
        foreach (StyleRule rule in candidateRules) {
            if (!rule.AppliesInTree(tree)) continue;
            if (!AreContainerConditionsApplicable(rule.ContainerConditions, containerContexts, environment,
                    budget.HasDeclarationLimit)) continue;
            if (!TryParsePseudoElementSelector(rule.Selector, out _, out HtmlPseudoElementKind ruleKind)
                || ruleKind != kind) continue;
            if (rule.OwnedSelector == null) budget.RecordSelectorEvaluation();
            if (!MatchesSelector(element, rule, budget)) continue;

            (matchedRules ??= new List<StyleRule>()).Add(rule);
        }

        if (matchedRules == null) return null;
        var properties = new Dictionary<string, CascadedProperty>(HtmlCssPropertyNameComparer.Instance);
        IReadOnlyDictionary<string, string>? originatingProperties =
            GetParentPropertiesWithEffectiveDisplay(originatingStyle, element);

        foreach (StyleRule rule in matchedRules) {
            foreach (KeyValuePair<string, StyleDeclaration> declaration in rule.Declarations) {
                if (!declaration.Value.IsSupported) continue;
                ApplyDeclaration(
                    properties,
                    originatingProperties,
                    declaration.Key,
                    declaration.Value.Value,
                    declaration.Value.IsImportant,
                    rule.Specificity,
                    rule.Order,
                    rule.LayerOrder,
                    valueAlreadyValidated: true,
                    declarationOrder: declaration.Value.DeclarationOrder,
                    customPropertyRegistrations: customPropertyRegistrations,
                    source: OfficeIMO.Html.Css.HtmlCssCascadeSourceKind.StyleRule,
                    selector: rule.Selector, layerName: rule.LayerName,
                    enforceResolutionLimits: budget.HasDeclarationLimit);
            }
        }

        IReadOnlyList<KeyValuePair<string, string>>? ignored = ResolveIgnoredDeclarations(matchedRules, null, properties);
        Dictionary<string, string> resolvedProperties = ResolveComputedProperties(properties, originatingProperties,
            out HashSet<string> inheritedProperties, out HashSet<string> resetProperties,
            out HashSet<string> originRevertedProperties,
            out HashSet<string> specifiedProperties,
            out Dictionary<string, HtmlCssCascadePriority> cascadePriorities,
            out Dictionary<string, OfficeIMO.Html.Css.HtmlCssCascadeTrace>? cascadeTraces,
            out HtmlRelativeFontKeywords relativeFont,
            includeCascadeTraces,
            customPropertyRegistrations,
            enforceResolutionLimits: budget.HasDeclarationLimit);
        MaterializeInitialFontValues(resolvedProperties, resetProperties, originRevertedProperties, cascadeTraces, environment.FontDefaults);
        HtmlComputedStyle style = HtmlComputedStyle.FromOwnedCollections(
            resolvedProperties, inheritedProperties, resetProperties, originRevertedProperties,
            specifiedProperties, cascadePriorities, cascadeTraces, relativeFont);
        style.IgnoredDeclarations = ignored;
        return style;
    }

}
