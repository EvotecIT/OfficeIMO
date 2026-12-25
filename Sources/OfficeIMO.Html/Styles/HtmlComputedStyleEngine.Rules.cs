using AngleSharp.Css.Dom;
using AngleSharp.Css.Parser;
using OfficeIMO.Html.Css;
using AngleSharp.Dom;
using AngleSharp.Html.Dom;

namespace OfficeIMO.Html;

public static partial class HtmlComputedStyleEngine {
    private const string RevertLayerSentinel = "var(--officeimo-internal-revert-layer)";
    private const string MarkerPseudoSentinel = "[data-officeimo-internal-marker-pseudo]";
    private const string FootnoteCallPseudoSentinel = "[data-officeimo-internal-footnote-call-pseudo]";
    private const string FootnoteMarkerPseudoSentinel = "[data-officeimo-internal-footnote-marker-pseudo]";
    private const string PlaceholderPseudoSentinel = "[data-officeimo-internal-placeholder-pseudo]";
    private const string GeneratedContentSentinelPrefix = "__officeimo_generated_content_";

    private static IReadOnlyList<StyleRule> ParseStyleRules(
        IHtmlDocument document,
        MediaEnvironment environment,
        HtmlCssProcessingBudget budget,
        StylesheetSyntaxCache? syntaxCache) {
        var rules = new List<StyleRule>();
        if (environment.IncludesLegacyMarkup && document.QuerySelector("q") != null) rules.AddRange(CreateQuotationRules());
        // Layer names of a shadow tree are its own and must not order the layers of the page.
        var layersByTree = new Dictionary<string, CascadeLayerRegistry>(StringComparer.Ordinal);
        // Raw recovery supplements declarations AngleSharp cannot retain. Match each
        // parsed author rule once so recovery neither duplicates it nor charges it twice.
        var parsedRuleMatches = new ParsedSelectorRegistry();
        foreach (IElement styleElement in document.QuerySelectorAll("style")) {
            if (!IsCssStyleElement(styleElement)) {
                continue;
            }

            if (!IsApplicableMedia(styleElement.GetAttribute("media") ?? string.Empty, environment)) {
                continue;
            }

            string css = HtmlStyleElementText.Read(styleElement);
            if (string.IsNullOrWhiteSpace(css)) {
                continue;
            }

            int firstRule = rules.Count;
            string? tree = styleElement.GetAttribute(HtmlShadowScope.TreeAttribute);
            if (!layersByTree.TryGetValue(tree ?? string.Empty, out CascadeLayerRegistry? layers))
                layersByTree.Add(tree ?? string.Empty, layers = new CascadeLayerRegistry());
            StylesheetSyntax sheet = syntaxCache != null && styleElement.HasAttribute("data-officeimo-source")
                ? syntaxCache.Get(css, budget) : ParseStylesheetSyntax(css, budget);
            Dictionary<string, Queue<HtmlCssQualifiedRule>> ownedRules =
                IndexOwnedQualifiedRules(sheet.OwnedSheet, sheet.NamespaceContext, environment, budget);
            foreach (var rule in sheet.ProviderSheet.Rules) {
                AddStyleRules(rule, rules, parsedRuleMatches, environment, budget, layers, ownedRules, sheet.NamespaceContext, 1, null, null, null);
            }
            AddRawRetainedStyleRules(css, 0, css.Length, sheet.RawRuleClosures, rules, parsedRuleMatches, environment, budget, sheet.NamespaceContext);
            if (tree != null) for (int index = firstRule; index < rules.Count; index++) rules[index].SetTree(tree);
        }

        return rules;
    }

    private static StylesheetSyntax ParseStylesheetSyntax(string css, HtmlCssProcessingBudget budget) {
        IReadOnlyDictionary<int, int> rawRuleClosures = HtmlCssRuleBlockScanner.Scan(css, budget);
        string parseCss = ExpandNestedConditionalRules(ElideFontFacePayloads(css, rawRuleClosures));
        parseCss = PreserveManagedGradientFunctions(PreserveRevertLayerDeclarations(parseCss));
        parseCss = ProtectManagedPseudoElements(ProtectGeneratedContentFunctions(parseCss));
        HtmlCssStyleSheet ownedSheet;
        try {
            ownedSheet = HtmlCssSyntaxParser.ParseStyleSheet(parseCss, budget.CreateStylesheetSyntaxOptions());
        } catch (HtmlLimitExceededException exception) when (exception.Owner == HtmlLimitOwners.CssSyntax) {
            throw budget.TranslateSyntaxLimit(exception);
        }
        parseCss = PreserveManagedDeclarations(parseCss, ownedSheet);
        return new StylesheetSyntax(ownedSheet, HtmlCssProviderParsers.ParseStyleSheetWithUnknownDeclarations(parseCss), rawRuleClosures);
    }

    internal sealed class StylesheetSyntax {
        internal StylesheetSyntax(HtmlCssStyleSheet ownedSheet, ICssStyleSheet providerSheet, IReadOnlyDictionary<int, int> rawRuleClosures) {
            OwnedSheet = ownedSheet;
            ProviderSheet = providerSheet;
            RawRuleClosures = rawRuleClosures;
            NamespaceContext = HtmlCssNamespaceContext.FromStyleSheet(ownedSheet);
        }

        internal HtmlCssStyleSheet OwnedSheet { get; }
        internal ICssStyleSheet ProviderSheet { get; }
        internal IReadOnlyDictionary<int, int> RawRuleClosures { get; }
        internal HtmlCssNamespaceContext NamespaceContext { get; }
    }

    // An adapter can share parsed syntax when all sections use the same conversion limits.
    // Rule matching, cascade, media selection and per-document budgets remain local.
    internal sealed class StylesheetSyntaxCache {
        private readonly Dictionary<string, StylesheetSyntax> _sheets = new(StringComparer.Ordinal);
        private int _cachedCharacters;

        internal StylesheetSyntax Get(string css, HtmlCssProcessingBudget budget) {
            if (_sheets.TryGetValue(css, out StylesheetSyntax? syntax)) return syntax;
            syntax = ParseStylesheetSyntax(css, budget);
            if (css.Length <= 16 * 1024 * 1024 - _cachedCharacters && _sheets.Count < 4096) {
                _sheets.Add(css, syntax);
                _cachedCharacters += css.Length;
            }
            return syntax;
        }
    }

    private const int ElidedFontFacePayloadMinimumLength = 1024;

    /// <summary>
    /// The cascade ignores @font-face rules, whose sources can embed megabytes of base64 that every
    /// preprocessing pass and both parsers would copy. Each long payload inside such a rule is
    /// replaced by a short valid one; only base64 alphabet characters are removed, so no block,
    /// string, comment or function boundary that a later pass looks for can change.
    /// </summary>
    private static string ElideFontFacePayloads(string css, IReadOnlyDictionary<int, int> closures) {
        if (css.Length < ElidedFontFacePayloadMinimumLength) return css;
        List<(int Start, int End)>? payloads = null;
        foreach (KeyValuePair<int, int> closure in closures) {
            if (closure.Value - closure.Key < ElidedFontFacePayloadMinimumLength
                || !HtmlCssRuleBlockScanner.IsFontFaceBlock(css, closure.Key)) continue;
            const string Marker = "base64,";
            int search = closure.Key + 1;
            while (search < closure.Value) {
                int marker = css.IndexOf(Marker, search, closure.Value - search, StringComparison.OrdinalIgnoreCase);
                if (marker < 0) break;
                int start = marker + Marker.Length;
                int end = Math.Min(closure.Value, HtmlInlinePayload.Base64End(css, start));
                // Only a payload that ends the URL is replaced; a following '*' could otherwise
                // join its last '/' into a comment opener that the shorter text no longer has.
                if (end - start >= ElidedFontFacePayloadMinimumLength && end < closure.Value
                    && (css[end] == ')' || css[end] == '"' || css[end] == '\'' || char.IsWhiteSpace(css[end]))) {
                    (payloads ??= new List<(int, int)>()).Add((start, end));
                }
                search = end;
            }
        }
        if (payloads == null) return css;
        // Malformed nested @font-face blocks report the same payload once per block.
        payloads = payloads.Distinct().OrderBy(static payload => payload.Start).ToList();
        // Sized for the text that remains; the payloads can be nearly all of the stylesheet.
        var builder = new System.Text.StringBuilder(Math.Max(16, css.Length - payloads.Sum(static payload => payload.End - payload.Start)));
        int cursor = 0;
        foreach ((int start, int end) in payloads) {
            builder.Append(css, cursor, start - cursor).Append("AAAA");
            cursor = end;
        }
        builder.Append(css, cursor, css.Length - cursor);
        return builder.ToString();
    }

    private static bool IsEffectivelyHidden(HtmlComputedStyle style) {
        return string.Equals(style.GetValue("display"), "none", StringComparison.OrdinalIgnoreCase)
            || string.Equals(style.GetValue("visibility"), "hidden", StringComparison.OrdinalIgnoreCase)
            || string.Equals(style.GetValue("visibility"), "collapse", StringComparison.OrdinalIgnoreCase);
    }

    private static bool IsColorProperty(string propertyName) {
        return propertyName.IndexOf("color", StringComparison.OrdinalIgnoreCase) >= 0;
    }

    private static bool IsCssStyleElement(IElement styleElement) {
        return HtmlResourcePipeline.IsCssStyleElement(styleElement);
    }

    private static void AddStyleRules(
        AngleSharp.Css.Dom.ICssRule rule,
        ICollection<StyleRule> rules,
        ParsedSelectorRegistry parsedRuleMatches,
        MediaEnvironment environment,
        HtmlCssProcessingBudget budget,
        CascadeLayerRegistry layers,
        IDictionary<string, Queue<OfficeIMO.Html.Css.HtmlCssQualifiedRule>> ownedRules,
        OfficeIMO.Html.Css.HtmlCssNamespaceContext namespaceContext,
        int depth,
        string? currentLayer,
        IReadOnlyList<string>? parentSelectors,
        IReadOnlyList<ContainerRuleCondition>? containerConditions,
        OfficeIMO.Html.Css.HtmlCssQualifiedRule? ownedRuleOverride = null) {
        budget.RecordNestingDepth(depth);
        var layerRule = rule as AngleSharp.Css.Dom.ICssLayerRule;
        if (layerRule != null) {
            if (layerRule.IsStatement) {
                layers.RegisterStatement(layerRule.Name, currentLayer);
                return;
            }
            (string layerName, _) = layers.RegisterBlock(layerRule.Name, currentLayer);
            foreach (var childRule in layerRule.Rules) {
                AddStyleRules(childRule, rules, parsedRuleMatches, environment, budget, layers, ownedRules, namespaceContext, depth + 1, layerName, parentSelectors, containerConditions);
            }
            return;
        }

        var containerRule = rule as AngleSharp.Css.Dom.ICssContainerRule;
        if (containerRule != null) {
            string containerName = containerRule.ContainerName?.Trim() ?? string.Empty;
            string containerQuery = containerRule.ContainerQuery?.Trim() ?? string.Empty;
            if (string.Equals(containerName, "style", StringComparison.OrdinalIgnoreCase)
                && containerQuery.StartsWith("(", StringComparison.Ordinal)) {
                containerName = string.Empty;
                containerQuery = "style" + containerQuery;
            }
            var nestedConditions = new List<ContainerRuleCondition>(containerConditions ?? Array.Empty<ContainerRuleCondition>()) {
                new ContainerRuleCondition(containerName, containerQuery)
            };
            foreach (var childRule in containerRule.Rules) {
                AddStyleRules(childRule, rules, parsedRuleMatches, environment, budget, layers, ownedRules, namespaceContext, depth + 1, currentLayer, parentSelectors, nestedConditions);
            }
            return;
        }

        var styleRule = rule as AngleSharp.Css.Dom.ICssStyleRule;
        if (styleRule != null) {
            IReadOnlyList<string> resolvedSelectors = ResolveNestedSelectors(
                RestoreManagedPseudoElements(styleRule.SelectorText ?? string.Empty), parentSelectors, budget);
            OfficeIMO.Html.Css.HtmlCssQualifiedRule? ownedRule = ownedRuleOverride ?? TryTakeOwnedQualifiedRule(
                ownedRules, resolvedSelectors, namespaceContext);
            IReadOnlyList<string>? ownedResolvedSelectors = ownedRule == null ? null : ResolveNestedSelectors(
                RestoreManagedPseudoElements(ownedRule.PreludeText), parentSelectors, budget);
            if (ownedRuleOverride != null && ownedResolvedSelectors != null) {
                TryConsumeOwnedQualifiedRule(ownedRules, ownedResolvedSelectors, namespaceContext, ownedRuleOverride);
            }
            if (TryAddInterleavedOwnedStyleRules(styleRule, resolvedSelectors, ownedResolvedSelectors,
                    rules, parsedRuleMatches,
                    environment, budget, layers, ownedRules, namespaceContext, depth, currentLayer,
                    containerConditions, ownedRule, parentSelectors == null)) return;
            AddStyleRule(styleRule, resolvedSelectors, rules, parsedRuleMatches, budget,
                currentLayer == null ? null : layers.GetOrder(currentLayer), currentLayer, containerConditions,
                ownedRule, namespaceContext, parentSelectors == null, ownedResolvedSelectors: ownedResolvedSelectors);
            foreach (var childRule in styleRule.Rules) {
                AddStyleRules(childRule, rules, parsedRuleMatches, environment, budget, layers, ownedRules, namespaceContext,
                    depth + 1, currentLayer, ownedResolvedSelectors ?? resolvedSelectors, containerConditions);
            }
            return;
        }

        var mediaRule = rule as AngleSharp.Css.Dom.ICssMediaRule;
        if (mediaRule != null && !IsApplicableMedia(mediaRule.ConditionText, environment)) {
            return;
        }

        if (IsSupportsRule(rule) && !IsApplicableSupports(GetConditionText(rule))) {
            return;
        }

        var groupingRule = rule as AngleSharp.Css.Dom.ICssGroupingRule;
        if (groupingRule == null) {
            return;
        }

        foreach (var childRule in groupingRule.Rules) {
            AddStyleRules(childRule, rules, parsedRuleMatches, environment, budget, layers, ownedRules, namespaceContext, depth + 1, currentLayer, parentSelectors, containerConditions);
        }
    }

    private static void AddStyleRule(
        AngleSharp.Css.Dom.ICssStyleRule styleRule,
        IReadOnlyList<string> resolvedSelectors,
        ICollection<StyleRule> rules,
        ParsedSelectorRegistry parsedRuleMatches,
        HtmlCssProcessingBudget budget,
        CascadeLayerOrder? layerOrder,
        string? layerName,
        IReadOnlyList<ContainerRuleCondition>? containerConditions,
        OfficeIMO.Html.Css.HtmlCssQualifiedRule? ownedRule,
        OfficeIMO.Html.Css.HtmlCssNamespaceContext namespaceContext,
        bool canUseProviderSelectorObjects,
        Dictionary<string, StyleDeclaration>? ownedDeclarationsOverride = null,
        bool recordParsedRule = true,
        IReadOnlyList<string>? ownedResolvedSelectors = null) {
        if (resolvedSelectors.Count == 0) return;
        string[] providerSelectors = resolvedSelectors.ToArray();
        string[] ownedSelectors = ownedRule == null
            ? Array.Empty<string>()
            : (ownedResolvedSelectors ?? resolvedSelectors).ToArray();
        bool useOwnedSelectors = CanUseOwnedSelectors(ownedSelectors, namespaceContext);
        bool useOwnedSelectorSources = useOwnedSelectors || CanUseHybridSelectors(ownedSelectors, namespaceContext);
        string[] selectors = useOwnedSelectorSources ? ownedSelectors : providerSelectors;
        IReadOnlyList<AngleSharp.Css.Dom.ISelector?> providerSelectorObjects = useOwnedSelectors || !canUseProviderSelectorObjects
            ? Enumerable.Repeat<AngleSharp.Css.Dom.ISelector?>(null, selectors.Length).ToArray()
            : GetProviderSelectorObjects(styleRule, selectors);
        bool[] retainedSelectors = selectors.Select(budget.CanRetainSelector).ToArray();
        for (int selectorIndex = 0; selectorIndex < selectors.Length; selectorIndex++) {
            string selector = selectors[selectorIndex];
            budget.RecordRuleCandidate();
            if (recordParsedRule) {
                RecordParsedRule(parsedRuleMatches, ParsedRuleKey(selector), providerSelectorObjects[selectorIndex]);
            }
        }
        Dictionary<string, StyleDeclaration>? ownedDeclarations = ownedRule == null
            ? null
            : ownedDeclarationsOverride ?? TryCreateOwnedDeclarations(ownedRule);
        if (!retainedSelectors.Any(retained => retained)) return;
        for (int selectorIndex = 0; selectorIndex < selectors.Length; selectorIndex++) {
            if (retainedSelectors[selectorIndex])
                budget.RecordRule(ownedDeclarations?.Count ?? styleRule.Style.Length);
        }

        var declarations = ownedDeclarations ?? new Dictionary<string, StyleDeclaration>(HtmlCssPropertyNameComparer.Instance);
        string? providerCssText = null;
        for (int i = 0; ownedDeclarations == null && i < styleRule.Style.Length; i++) {
            string parsedPropertyName = styleRule.Style[i];
            string propertyName = RestoreManagedDeclarationName(parsedPropertyName);
            if (!string.IsNullOrWhiteSpace(propertyName)
                && (SupportedProperties.Contains(propertyName) || propertyName.StartsWith("--", StringComparison.Ordinal))) {
                bool important = string.Equals(styleRule.Style.GetPropertyPriority(parsedPropertyName), "important", StringComparison.OrdinalIgnoreCase);
                var candidate = new StyleDeclaration(propertyName,
                    RestoreProtectedDeclarationValue(styleRule.Style.GetPropertyValue(parsedPropertyName)), important) { DeclarationOrder = i + 1 };
                if (!candidate.IsSupported) continue;
                if (declarations.TryGetValue(propertyName, out StyleDeclaration? existing) && existing.IsImportant && !important) continue;
                declarations[propertyName] = candidate;
            }
        }
        if (ownedDeclarations == null && ownedRule != null) RetainAuthoredProviderFallbackDeclarations(ownedRule, declarations);

        // AngleSharp can retain a var()-backed shorthand while enumerating only empty
        // expanded longhands. Query supported properties directly so the cascade keeps
        // the authored shorthand for custom-property resolution.
        if (ownedDeclarations == null) {
            ProviderDeclarationQuery providerQueries = budget.ProviderDeclarationQueries.For(styleRule.Style);
            foreach (string propertyName in SupportedProperties) {
                if (declarations.ContainsKey(propertyName) || !providerQueries.CanHaveValue(propertyName)) continue;
                // AngleSharp can synthesize shorthands from longhands (for
                // example border-top from border-color). Such projections
                // must not reset an earlier authored border width or style.
                if ((propertyName is "flex" or "border" or "border-top" or "border-right" or "border-bottom" or "border-left")
                    && !HasAuthoredDeclaration(ownedRule, providerCssText ??= styleRule.CssText, propertyName)) continue;
                string propertyValue = styleRule.Style.GetPropertyValue(propertyName);
                if (string.IsNullOrWhiteSpace(propertyValue)) continue;
                declarations[propertyName] = new StyleDeclaration(
                    propertyName,
                    RestoreProtectedDeclarationValue(propertyValue),
                    string.Equals(styleRule.Style.GetPropertyPriority(propertyName), "important", StringComparison.OrdinalIgnoreCase));
            }
        }
        if (ownedDeclarations == null) {
            RemoveSyntheticAnimationName(providerCssText ??= styleRule.CssText, declarations);
            AddRetainedUnknownDeclarations(providerCssText, declarations);
        }

        IReadOnlyList<IgnoredDeclaration>? ignored = ownedDeclarations == null && ownedRule != null
            ? FindIgnoredDeclarations(ownedRule.Declarations) : null;
        int declarationOrder = 0;
        foreach (StyleDeclaration declaration in declarations.Values.OrderBy(item => item.DeclarationOrder)) declaration.DeclarationOrder = declarationOrder++;

        for (int selectorIndex = 0; selectorIndex < selectors.Length; selectorIndex++) {
            string selector = selectors[selectorIndex];
            if (retainedSelectors[selectorIndex] && (declarations.Count > 0 || ignored != null)) {
                rules.Add(new StyleRule(selector, CalculateSpecificity(selector), rules.Count, declarations, layerOrder,
                    layerName, containerConditions, namespaceContext, providerSelectorObjects[selectorIndex]) { IgnoredDeclarations = ignored });
                if (declarations.ContainsKey("string-set")) {
                    RecordParsedRule(parsedRuleMatches, ParsedRetainedRuleKey(selector), providerSelectorObjects[selectorIndex]);
                }
            }
        }
    }

    private static IReadOnlyList<AngleSharp.Css.Dom.ISelector?> GetProviderSelectorObjects(
        AngleSharp.Css.Dom.ICssStyleRule styleRule,
        IReadOnlyList<string> selectors) {
        var result = new AngleSharp.Css.Dom.ISelector?[selectors.Count];
        if (selectors.Count > 1) {
            var visitor = new ProviderSelectorListVisitor();
            styleRule.Selector.Accept(visitor);
            IReadOnlyList<AngleSharp.Css.Dom.ISelector> list = visitor.Selectors;
            if (list.Count != selectors.Count) return result;
            for (int index = 0; index < selectors.Count; index++)
                if (!TryParsePseudoElementSelector(selectors[index], out _, out _)) result[index] = list[index];
        } else if (selectors.Count == 1 && !TryParsePseudoElementSelector(selectors[0], out _, out _)) {
            result[0] = styleRule.Selector;
        }
        return result;
    }

    private sealed class ProviderSelectorListVisitor : AngleSharp.Css.ISelectorVisitor {
        private IReadOnlyList<AngleSharp.Css.Dom.ISelector>? _selectors;
        internal IReadOnlyList<AngleSharp.Css.Dom.ISelector> Selectors =>
            _selectors ?? Array.Empty<AngleSharp.Css.Dom.ISelector>();
        public void List(IEnumerable<AngleSharp.Css.Dom.ISelector> selectors) => _selectors ??= selectors.ToArray();
        public void Attribute(string name, string operation, string? value) { }
        public void Type(string name) { }
        public void Id(string id) { }
        public void Child(string name, int step, int offset, AngleSharp.Css.Dom.ISelector kind) { }
        public void Class(string name) { }
        public void PseudoClass(string name) { }
        public void PseudoElement(string name) { }
        public void Combinator(IEnumerable<AngleSharp.Css.Dom.ISelector> selectors, IEnumerable<string> combinators) { }
        public void Many(IEnumerable<AngleSharp.Css.Dom.ISelector> selectors) { }
    }

    private static IReadOnlyList<string> ResolveNestedSelectors(
        string selectorText,
        IReadOnlyList<string>? parentSelectors,
        HtmlCssProcessingBudget budget) {
        string[] children = SplitSelectorList(selectorText)
            .Select(selector => selector.Trim())
            .Where(selector => selector.Length > 0)
            .ToArray();
        long resolvedCharacters = children.Length == 0 ? 0L : children.Length - 1L;
        if (parentSelectors == null || parentSelectors.Count == 0) {
            foreach (string child in children) resolvedCharacters += child.Length;
            budget.ValidateResolvedSelectorList(children.Length, resolvedCharacters);
            return children;
        }
        long parentCharacters = 5L + parentSelectors.Count - 1L;
        foreach (string parentSelector in parentSelectors) parentCharacters += parentSelector.Length;
        foreach (string child in children) {
            long nestingSelectors = CountNestingSelectorTokens(child);
            resolvedCharacters += nestingSelectors > 0
                ? child.Length + nestingSelectors * (parentCharacters - 1L)
                : parentCharacters + 1L + child.Length;
        }
        budget.ValidateResolvedSelectorList(children.Length, resolvedCharacters);
        string parent = ":is(" + string.Join(",", parentSelectors) + ")";
        var resolved = new List<string>(children.Length);
        foreach (string child in children) {
            string nested = ReplaceNestingSelectorTokens(child, parent, out bool replaced);
            resolved.Add(replaced
                ? nested
                : parent + " " + child);
        }
        return resolved.AsReadOnly();
    }

    private static int CountNestingSelectorTokens(string selector) {
        int count = 0;
        char quote = '\0';
        int attributeDepth = 0;
        for (int index = 0; index < selector.Length; index++) {
            char current = selector[index];
            if (current == '\\') {
                if (index + 1 < selector.Length) index++;
                continue;
            }
            if (quote != '\0') {
                if (current == quote) quote = '\0';
                continue;
            }
            if (current == '/' && index + 1 < selector.Length && selector[index + 1] == '*') {
                int commentEnd = selector.IndexOf("*/", index + 2, StringComparison.Ordinal);
                if (commentEnd < 0) break;
                index = commentEnd + 1;
                continue;
            }
            if (current is '\'' or '"') {
                quote = current;
            } else if (current == '[') {
                attributeDepth++;
            } else if (current == ']' && attributeDepth > 0) {
                attributeDepth--;
            } else if (current == '&' && attributeDepth == 0) {
                count++;
            }
        }
        return count;
    }

    private static string ReplaceNestingSelectorTokens(string selector, string parent, out bool replaced) {
        replaced = false;
        var result = new System.Text.StringBuilder(selector.Length + parent.Length);
        char quote = '\0';
        int attributeDepth = 0;
        for (int index = 0; index < selector.Length; index++) {
            char current = selector[index];
            if (current == '\\') {
                result.Append(current);
                if (index + 1 < selector.Length) result.Append(selector[++index]);
                continue;
            }
            if (quote != '\0') {
                result.Append(current);
                if (current == quote) quote = '\0';
                continue;
            }
            if (current == '/' && index + 1 < selector.Length && selector[index + 1] == '*') {
                int commentEnd = selector.IndexOf("*/", index + 2, StringComparison.Ordinal);
                if (commentEnd < 0) {
                    result.Append(selector, index, selector.Length - index);
                    break;
                }
                result.Append(selector, index, commentEnd + 2 - index);
                index = commentEnd + 1;
                continue;
            }
            if (current is '\'' or '"') {
                quote = current;
                result.Append(current);
                continue;
            }
            if (current == '[') {
                attributeDepth++;
                result.Append(current);
                continue;
            }
            if (current == ']' && attributeDepth > 0) {
                attributeDepth--;
                result.Append(current);
                continue;
            }
            if (current == '&' && attributeDepth == 0) {
                result.Append(parent);
                replaced = true;
                continue;
            }
            result.Append(current);
        }
        return result.ToString();
    }

    private static string RestoreRevertLayerKeyword(string value) =>
        IsProtectedRevertLayerValue(value) ? "revert-layer" : value;

    private static bool IsProtectedRevertLayerValue(string value) {
        int start = SkipCssWhitespaceAndCommentsForward(value, 0);
        if (start + RevertLayerSentinel.Length > value.Length
            || string.Compare(value, start, RevertLayerSentinel, 0, RevertLayerSentinel.Length, StringComparison.OrdinalIgnoreCase) != 0) {
            return false;
        }
        return SkipCssWhitespaceAndCommentsForward(value, start + RevertLayerSentinel.Length) == value.Length;
    }

    private static string RestoreProtectedDeclarationValue(string value) =>
        RestoreGeneratedContentFunctions(RestoreManagedGradientFunctions(RestoreRevertLayerKeyword(value)));

    private static string ProtectGeneratedContentFunctions(string css) {
        if (string.IsNullOrEmpty(css)
            || css.IndexOf("target-text", StringComparison.OrdinalIgnoreCase) < 0
                && css.IndexOf("target-counter", StringComparison.OrdinalIgnoreCase) < 0
                && css.IndexOf("leader", StringComparison.OrdinalIgnoreCase) < 0) return css;

        var output = new System.Text.StringBuilder(css.Length);
        int copied = 0;
        for (int index = 0; index + 7 <= css.Length; index++) {
            if (string.Compare(css, index, "content", 0, 7, StringComparison.OrdinalIgnoreCase) != 0
                || index > 0 && IsCssIdentifierCharacter(css[index - 1])
                || index + 7 < css.Length && IsCssIdentifierCharacter(css[index + 7])) continue;
            int before = SkipCssWhitespaceAndCommentsBackward(css, index - 1);
            if (before < 0 || css[before] != '{' && css[before] != ';') continue;
            int colon = SkipCssWhitespaceAndCommentsForward(css, index + 7);
            if (colon >= css.Length || css[colon] != ':') continue;
            int valueStart = colon + 1;
            int valueEnd = FindDeclarationValueEnd(css, valueStart);
            if (valueEnd <= valueStart) continue;
            string value = css.Substring(valueStart, valueEnd - valueStart);
            if (value.IndexOf("target-text", StringComparison.OrdinalIgnoreCase) < 0
                && value.IndexOf("target-counter", StringComparison.OrdinalIgnoreCase) < 0
                && value.IndexOf("leader", StringComparison.OrdinalIgnoreCase) < 0) continue;
            string raw = StripTrailingImportant(value.Trim(), out bool important);
            string encoded = Convert.ToBase64String(System.Text.Encoding.UTF8.GetBytes(raw));
            output.Append(css, copied, valueStart - copied)
                .Append('"').Append(GeneratedContentSentinelPrefix).Append(encoded).Append('"');
            if (important) output.Append(" !important");
            copied = valueEnd;
            index = valueEnd - 1;
        }
        if (copied == 0) return css;
        output.Append(css, copied, css.Length - copied);
        return output.ToString();
    }

    private static int FindDeclarationValueEnd(string css, int start) {
        int parentheses = 0;
        char quote = '\0';
        for (int index = start; index < css.Length; index++) {
            char current = css[index];
            if (quote != '\0') {
                if (current == quote && !IsEscaped(css, index)) quote = '\0';
                continue;
            }
            if (current == '\'' || current == '"') quote = current;
            else if (current == '/' && index + 1 < css.Length && css[index + 1] == '*') {
                int close = css.IndexOf("*/", index + 2, StringComparison.Ordinal);
                index = close < 0 ? css.Length : close + 1;
            } else if (current == '(') parentheses++;
            else if (current == ')' && parentheses > 0) parentheses--;
            else if (parentheses == 0 && (current == ';' || current == '}')) return index;
        }
        return css.Length;
    }

    private static string RestoreGeneratedContentFunctions(string value) {
        string trimmed = value.Trim();
        if (trimmed.Length < GeneratedContentSentinelPrefix.Length + 2
            || trimmed[0] != trimmed[trimmed.Length - 1]
            || trimmed[0] != '\'' && trimmed[0] != '"') return value;
        string payload = trimmed.Substring(1, trimmed.Length - 2);
        if (!payload.StartsWith(GeneratedContentSentinelPrefix, StringComparison.Ordinal)) return value;
        try {
            byte[] bytes = Convert.FromBase64String(payload.Substring(GeneratedContentSentinelPrefix.Length));
            return System.Text.Encoding.UTF8.GetString(bytes);
        } catch (FormatException) {
            return value;
        }
    }

    private static string ProtectManagedPseudoElements(string css) {
        if (string.IsNullOrEmpty(css)
            || css.IndexOf("::marker", StringComparison.OrdinalIgnoreCase) < 0
                && css.IndexOf("::footnote-call", StringComparison.OrdinalIgnoreCase) < 0
                && css.IndexOf("::footnote-marker", StringComparison.OrdinalIgnoreCase) < 0
                && css.IndexOf("::placeholder", StringComparison.OrdinalIgnoreCase) < 0
                && css.IndexOf("::-webkit-input-placeholder", StringComparison.OrdinalIgnoreCase) < 0) return css;
        var result = new System.Text.StringBuilder(css.Length + 16);
        char quote = '\0';
        for (int index = 0; index < css.Length;) {
            char current = css[index];
            if (quote != '\0') {
                result.Append(current);
                if (current == quote && !IsEscaped(css, index)) quote = '\0';
                index++;
                continue;
            }
            if (current == '\'' || current == '"') {
                quote = current;
                result.Append(current);
                index++;
                continue;
            }
            if (current == '/' && index + 1 < css.Length && css[index + 1] == '*') {
                int close = css.IndexOf("*/", index + 2, StringComparison.Ordinal);
                int end = close < 0 ? css.Length : close + 2;
                result.Append(css, index, end - index);
                index = end;
                continue;
            }
            if (TryProtectPseudoElement(css, index, "::-webkit-input-placeholder", PlaceholderPseudoSentinel, result, out int consumed)
                || TryProtectPseudoElement(css, index, "::placeholder", PlaceholderPseudoSentinel, result, out consumed)
                || TryProtectPseudoElement(css, index, "::footnote-marker", FootnoteMarkerPseudoSentinel, result, out consumed)
                || TryProtectPseudoElement(css, index, "::footnote-call", FootnoteCallPseudoSentinel, result, out consumed)
                || TryProtectPseudoElement(css, index, "::marker", MarkerPseudoSentinel, result, out consumed)) {
                index += consumed;
                continue;
            }
            result.Append(current);
            index++;
        }
        return result.ToString();
    }

    private static bool TryProtectPseudoElement(
        string css,
        int index,
        string pseudoElement,
        string sentinel,
        System.Text.StringBuilder result,
        out int consumed) {
        if (index + pseudoElement.Length <= css.Length
            && string.Compare(css, index, pseudoElement, 0, pseudoElement.Length, StringComparison.OrdinalIgnoreCase) == 0
            && (index + pseudoElement.Length == css.Length || !IsCssIdentifierCharacter(css[index + pseudoElement.Length]))) {
            result.Append(sentinel);
            consumed = pseudoElement.Length;
            return true;
        }
        consumed = 0;
        return false;
    }

    private static string RestoreManagedPseudoElements(string selector) =>
        selector.Replace(MarkerPseudoSentinel, "::marker")
            .Replace(FootnoteCallPseudoSentinel, "::footnote-call")
            .Replace(FootnoteMarkerPseudoSentinel, "::footnote-marker")
            .Replace(PlaceholderPseudoSentinel, "::placeholder");

    private static string PreserveRevertLayerDeclarations(string css) {
        const string keyword = "revert-layer";
        // Only a keyword occurrence is rewritten; without one the text is returned as is.
        if (css.IndexOf(keyword, StringComparison.OrdinalIgnoreCase) < 0) return css;
        var result = new System.Text.StringBuilder(css.Length);
        char quote = '\0';
        for (int index = 0; index < css.Length;) {
            char current = css[index];
            if (quote != '\0') {
                result.Append(current);
                if (current == quote && !IsEscaped(css, index)) quote = '\0';
                index++;
                continue;
            }
            if (current == '\'' || current == '"') {
                quote = current;
                result.Append(current);
                index++;
                continue;
            }
            if (current == '/' && index + 1 < css.Length && css[index + 1] == '*') {
                int close = css.IndexOf("*/", index + 2, StringComparison.Ordinal);
                int end = close < 0 ? css.Length : close + 2;
                result.Append(css, index, end - index);
                index = end;
                continue;
            }
            if (index + keyword.Length <= css.Length
                && string.Compare(css, index, keyword, 0, keyword.Length, StringComparison.OrdinalIgnoreCase) == 0
                && IsStandaloneDeclarationValue(css, index, keyword.Length)) {
                result.Append(RevertLayerSentinel);
                index += keyword.Length;
                continue;
            }
            result.Append(current);
            index++;
        }
        return result.ToString();
    }

    private static bool IsStandaloneDeclarationValue(string css, int start, int length) {
        int before = SkipCssWhitespaceAndCommentsBackward(css, start - 1);
        if (before < 0 || css[before] != ':') return false;
        int after = SkipCssWhitespaceAndCommentsForward(css, start + length);
        if (after < css.Length && css[after] == '!') {
            after = SkipCssWhitespaceAndCommentsForward(css, after + 1);
            const string important = "important";
            if (after + important.Length > css.Length
                || string.Compare(css, after, important, 0, important.Length, StringComparison.OrdinalIgnoreCase) != 0) {
                return false;
            }
            after = SkipCssWhitespaceAndCommentsForward(css, after + important.Length);
        }
        return after < css.Length && (css[after] == ';' || css[after] == '}');
    }

    private static int SkipCssWhitespaceAndCommentsForward(string css, int index) {
        while (index < css.Length) {
            if (char.IsWhiteSpace(css[index])) {
                index++;
                continue;
            }
            if (css[index] != '/' || index + 1 >= css.Length || css[index + 1] != '*') return index;
            int close = css.IndexOf("*/", index + 2, StringComparison.Ordinal);
            if (close < 0) return css.Length;
            index = close + 2;
        }
        return index;
    }

    private static int SkipCssWhitespaceAndCommentsBackward(string css, int index) {
        while (index >= 0) {
            if (char.IsWhiteSpace(css[index])) {
                index--;
                continue;
            }
            if (css[index] != '/' || index == 0 || css[index - 1] != '*') return index;
            int open = css.LastIndexOf("/*", index - 1, StringComparison.Ordinal);
            if (open < 0) return index;
            index = open - 1;
        }
        return index;
    }

    private static string ExpandNestedConditionalRules(string css) {
        if (string.IsNullOrEmpty(css) || css.IndexOf('@') < 0) return css;
        var output = new System.Text.StringBuilder(css.Length);
        int cursor = 0;
        while (TryFindNextTopLevelBlock(css, cursor, out int preludeStart, out int open, out int close)) {
            output.Append(css, cursor, preludeStart - cursor);
            string prelude = css.Substring(preludeStart, open - preludeStart).Trim();
            string body = css.Substring(open + 1, close - open - 1);
            if (IsConditionalGroupingPrelude(prelude)) {
                output.Append(prelude).Append('{').Append(ExpandNestedConditionalRules(body)).Append('}');
            } else if (!prelude.StartsWith("@", StringComparison.Ordinal)) {
                AppendNestedStyleRuleExpansion(output, prelude, body);
            } else {
                output.Append(prelude).Append('{').Append(body).Append('}');
            }
            cursor = close + 1;
        }
        output.Append(css, cursor, css.Length - cursor);
        return output.ToString();
    }

    private static void AppendNestedStyleRuleExpansion(
        System.Text.StringBuilder output,
        string selector,
        string body) {
        int cursor = 0;
        while (TryFindNestedConditionalBlock(body, cursor, out int start, out int open, out int close)) {
            AppendStyleRuleSegment(output, selector, body, cursor, start - cursor);
            string prelude = body.Substring(start, open - start).Trim();
            string nestedBody = body.Substring(open + 1, close - open - 1);
            output.Append(prelude).Append('{')
                .Append(ExpandNestedConditionalRules(selector + "{" + nestedBody + "}"))
                .Append('}');
            cursor = close + 1;
        }
        AppendStyleRuleSegment(output, selector, body, cursor, body.Length - cursor);
    }

    private static void AppendStyleRuleSegment(
        System.Text.StringBuilder output,
        string selector,
        string body,
        int start,
        int length) {
        if (length <= 0) return;
        string segment = body.Substring(start, length);
        if (string.IsNullOrWhiteSpace(segment)) return;
        output.Append(selector).Append('{').Append(segment).Append('}');
    }

    private static bool TryFindNextTopLevelBlock(
        string css,
        int start,
        out int preludeStart,
        out int open,
        out int close) {
        preludeStart = open = close = -1;
        int candidateStart = start;
        char quote = '\0';
        for (int index = start; index < css.Length; index++) {
            char current = css[index];
            if (quote != '\0') {
                if (current == quote && !IsEscaped(css, index)) quote = '\0';
                continue;
            }
            if (current == '\'' || current == '"') {
                quote = current;
                continue;
            }
            if (current == '/' && index + 1 < css.Length && css[index + 1] == '*') {
                int commentClose = css.IndexOf("*/", index + 2, StringComparison.Ordinal);
                index = commentClose < 0 ? css.Length : commentClose + 1;
                continue;
            }
            if (current == ';') {
                candidateStart = index + 1;
                continue;
            }
            if (current != '{') continue;
            int matching = FindMatchingCssBrace(css, index);
            if (matching < 0) return false;
            preludeStart = candidateStart;
            while (preludeStart < index && char.IsWhiteSpace(css[preludeStart])) preludeStart++;
            open = index;
            close = matching;
            return preludeStart < open;
        }
        return false;
    }

    private static bool TryFindNestedConditionalBlock(
        string body,
        int start,
        out int blockStart,
        out int open,
        out int close) {
        blockStart = open = close = -1;
        int depth = 0;
        char quote = '\0';
        for (int index = start; index < body.Length; index++) {
            char current = body[index];
            if (quote != '\0') {
                if (current == quote && !IsEscaped(body, index)) quote = '\0';
                continue;
            }
            if (current == '\'' || current == '"') {
                quote = current;
                continue;
            }
            if (current == '/' && index + 1 < body.Length && body[index + 1] == '*') {
                int commentClose = body.IndexOf("*/", index + 2, StringComparison.Ordinal);
                index = commentClose < 0 ? body.Length : commentClose + 1;
                continue;
            }
            if (current == '{') {
                depth++;
                continue;
            }
            if (current == '}' && depth > 0) {
                depth--;
                continue;
            }
            if (depth != 0 || current != '@') continue;
            int keywordEnd = index + 1;
            while (keywordEnd < body.Length && (char.IsLetter(body[keywordEnd]) || body[keywordEnd] == '-')) keywordEnd++;
            string keyword = body.Substring(index, keywordEnd - index);
            if (!IsConditionalGroupingPrelude(keyword)) continue;
            int candidateOpen = FindConditionalBlockOpen(body, keywordEnd);
            if (candidateOpen < 0) continue;
            int candidateClose = FindMatchingCssBrace(body, candidateOpen);
            if (candidateClose < 0) return false;
            blockStart = index;
            open = candidateOpen;
            close = candidateClose;
            return true;
        }
        return false;
    }

    private static int FindConditionalBlockOpen(string text, int start) {
        int parentheses = 0;
        char quote = '\0';
        for (int index = start; index < text.Length; index++) {
            char current = text[index];
            if (quote != '\0') {
                if (current == quote && !IsEscaped(text, index)) quote = '\0';
                continue;
            }
            if (current == '\'' || current == '"') quote = current;
            else if (current == '(') parentheses++;
            else if (current == ')' && parentheses > 0) parentheses--;
            else if (parentheses == 0 && current == ';') return -1;
            else if (parentheses == 0 && current == '{') return index;
        }
        return -1;
    }

    private static int FindMatchingCssBrace(string text, int open) {
        int depth = 0;
        char quote = '\0';
        for (int index = open; index < text.Length; index++) {
            char current = text[index];
            if (quote != '\0') {
                if (current == quote && !IsEscaped(text, index)) quote = '\0';
                continue;
            }
            if (current == '\'' || current == '"') {
                quote = current;
                continue;
            }
            if (current == '/' && index + 1 < text.Length && text[index + 1] == '*') {
                int commentClose = text.IndexOf("*/", index + 2, StringComparison.Ordinal);
                index = commentClose < 0 ? text.Length : commentClose + 1;
                continue;
            }
            if (current == '{') depth++;
            else if (current == '}' && --depth == 0) return index;
        }
        return -1;
    }

    private static bool IsConditionalGroupingPrelude(string prelude) {
        string normalized = prelude.TrimStart();
        return StartsWithAtRuleName(normalized, "@media")
            || StartsWithAtRuleName(normalized, "@supports")
            || StartsWithAtRuleName(normalized, "@layer")
            || StartsWithAtRuleName(normalized, "@container");
    }

    private static bool StartsWithAtRuleName(string value, string name) =>
        value.StartsWith(name, StringComparison.OrdinalIgnoreCase)
        && (value.Length == name.Length || char.IsWhiteSpace(value[name.Length]) || value[name.Length] == '(');

    private static void AddRawRetainedStyleRules(
        string css,
        int start,
        int end,
        IReadOnlyDictionary<int, int> closures,
        ICollection<StyleRule> rules,
        ParsedSelectorRegistry parsedRuleMatches,
        MediaEnvironment environment,
        HtmlCssProcessingBudget budget,
        OfficeIMO.Html.Css.HtmlCssNamespaceContext namespaceContext) {
        int cursor = start;
        while (cursor < end) {
            SkipRawWhitespaceAndComments(css, ref cursor, end);
            if (cursor >= end) break;
            int preludeStart = cursor;
            int open = FindRawRuleOpen(css, cursor, end);
            if (open < 0) {
                if (open != -1) {
                    cursor = ~open + 1;
                    continue;
                }
                break;
            }
            if (!closures.TryGetValue(open, out int close) || close >= end) break;
            string prelude = css.Substring(preludeStart, open - preludeStart).Trim();
            if (prelude.StartsWith("@media", StringComparison.OrdinalIgnoreCase)) {
                string condition = prelude.Substring(6).Trim();
                if (IsApplicableMedia(condition, environment)) {
                    AddRawRetainedStyleRules(css, open + 1, close, closures, rules, parsedRuleMatches, environment, budget, namespaceContext);
                }
            } else if (prelude.StartsWith("@supports", StringComparison.OrdinalIgnoreCase)) {
                string condition = prelude.Substring(9).Trim();
                if (IsApplicableSupports(condition)) {
                    AddRawRetainedStyleRules(css, open + 1, close, closures, rules, parsedRuleMatches, environment, budget, namespaceContext);
                }
            } else if (!prelude.StartsWith("@", StringComparison.Ordinal)) {
                AddRawRetainedStyleRule(prelude, css.Substring(open + 1, close - open - 1), rules, parsedRuleMatches, budget, namespaceContext);
            }
            cursor = close + 1;
        }
    }

    private static void AddRawRetainedStyleRule(
        string selectorText,
        string body,
        ICollection<StyleRule> rules,
        ParsedSelectorRegistry parsedRuleMatches,
        HtmlCssProcessingBudget budget,
        OfficeIMO.Html.Css.HtmlCssNamespaceContext namespaceContext) {
        var declarations = new Dictionary<string, StyleDeclaration>(HtmlCssPropertyNameComparer.Instance);
        foreach (string declaration in SplitCssDeclarations(StripCssCommentsOutsideStrings(body))) {
            int separator = declaration.IndexOf(':');
            if (separator <= 0) continue;
            string propertyName = declaration.Substring(0, separator).Trim();
            if (!ShouldRetainRawDeclaration(propertyName, declaration.Substring(separator + 1))) continue;
            string value = declaration.Substring(separator + 1).Trim();
            value = StripTrailingImportant(value, out bool important);
            if (!propertyName.StartsWith("--", StringComparison.Ordinal)) value = HtmlCssValueFunctions.FoldNumericMath(value);
            if (value.Length > 0 && IsSupportedDeclarationValue(propertyName, value)) {
                SetDeclarationInSourceOrder(declarations, propertyName, value, important);
            }
        }
        if (declarations.Count == 0) return;
        string[] selectors = SplitSelectorList(selectorText)
            .Select(selector => selector.Trim())
            .Where(selector => selector.Length > 0)
            .ToArray();
        string[] parsedKeys = selectors.Select(ParsedRuleKey).ToArray();
        if (selectors.Length == 0) return;
        bool providerAcceptedAll = parsedRuleMatches.CanConsumeAll(parsedKeys);
        if (!providerAcceptedAll && !CanUseOwnedSelectors(selectors, namespaceContext)) return;
        for (int index = 0; index < selectors.Length; index++) {
            string selector = selectors[index];
            AngleSharp.Css.Dom.ISelector? providerSelector = null;
            if (providerAcceptedAll) {
                parsedRuleMatches.TryConsume(parsedKeys[index], out providerSelector);
                if (parsedRuleMatches.TryConsume(ParsedRetainedRuleKey(selector), out _)) continue;
            } else {
                budget.RecordRuleCandidate();
                if (budget.CanRetainSelector(selector)) budget.RecordRule(declarations.Count);
            }
            if (budget.CanRetainSelector(selector)) {
                rules.Add(new StyleRule(selector, CalculateSpecificity(selector), rules.Count, declarations,
                    namespaceContext: namespaceContext, providerSelector: providerSelector));
            }
        }
    }

    private static bool ShouldRetainRawDeclaration(string propertyName, string rawValue) {
        if (string.Equals(propertyName, "string-set", StringComparison.OrdinalIgnoreCase)) return true;
        if (!string.Equals(propertyName, "grid-template-columns", StringComparison.OrdinalIgnoreCase)
            && !string.Equals(propertyName, "grid-template-rows", StringComparison.OrdinalIgnoreCase)) return false;
        string value = StripTrailingImportant(rawValue.Trim(), out _);
        return value.Equals("subgrid", StringComparison.OrdinalIgnoreCase)
            || value.StartsWith("subgrid ", StringComparison.OrdinalIgnoreCase)
            || value.StartsWith("subgrid[", StringComparison.OrdinalIgnoreCase);
    }

    private static void RecordParsedRule(
        ParsedSelectorRegistry parsedRuleMatches,
        string key,
        AngleSharp.Css.Dom.ISelector? providerSelector) => parsedRuleMatches.Record(key, providerSelector);

    private sealed class ParsedSelectorRegistry {
        private readonly Dictionary<string, Queue<AngleSharp.Css.Dom.ISelector?>> _selectors =
            new Dictionary<string, Queue<AngleSharp.Css.Dom.ISelector?>>(StringComparer.Ordinal);

        internal void Record(string key, AngleSharp.Css.Dom.ISelector? selector) {
            if (!_selectors.TryGetValue(key, out Queue<AngleSharp.Css.Dom.ISelector?>? queue)) {
                queue = new Queue<AngleSharp.Css.Dom.ISelector?>();
                _selectors.Add(key, queue);
            }
            queue.Enqueue(selector);
        }

        internal bool CanConsumeAll(IEnumerable<string> keys) {
            var required = new Dictionary<string, int>(StringComparer.Ordinal);
            foreach (string key in keys) {
                required.TryGetValue(key, out int count);
                required[key] = count + 1;
            }
            foreach (KeyValuePair<string, int> item in required)
                if (!_selectors.TryGetValue(item.Key, out Queue<AngleSharp.Css.Dom.ISelector?>? queue)
                    || queue.Count < item.Value) return false;
            return true;
        }

        internal bool TryConsume(string key, out AngleSharp.Css.Dom.ISelector? selector) {
            if (!_selectors.TryGetValue(key, out Queue<AngleSharp.Css.Dom.ISelector?>? queue) || queue.Count == 0) {
                selector = null;
                return false;
            }
            selector = queue.Dequeue();
            if (queue.Count == 0) _selectors.Remove(key);
            return true;
        }
    }

    private static string ParsedRuleKey(string selector) => "rule\u001f" + selector.Trim();

    private static string ParsedRetainedRuleKey(string selector) => "retained\u001f" + selector.Trim();

    private static int FindRawRuleOpen(string css, int start, int end) {
        char quote = '\0';
        for (int index = start; index < end; index++) {
            char current = css[index];
            if (quote != '\0') {
                if (current == quote && !IsEscaped(css, index)) quote = '\0';
                continue;
            }
            if (current == '\'' || current == '"') quote = current;
            else if (current == '/' && index + 1 < end && css[index + 1] == '*') {
                index = css.IndexOf("*/", index + 2, StringComparison.Ordinal);
                if (index < 0 || index >= end) return -1;
                index++;
            } else if (current == '{' && !IsEscaped(css, index)) return index;
            else if (current == ';' && !IsEscaped(css, index)) return ~index;
        }
        return -1;
    }

    private static void SkipRawWhitespaceAndComments(string css, ref int cursor, int end) {
        while (cursor < end) {
            if (char.IsWhiteSpace(css[cursor])) {
                cursor++;
                continue;
            }
            if (css[cursor] == '/' && cursor + 1 < end && css[cursor + 1] == '*') {
                int close = css.IndexOf("*/", cursor + 2, StringComparison.Ordinal);
                cursor = close < 0 || close >= end ? end : close + 2;
                continue;
            }
            break;
        }
    }

    private static void AddRetainedUnknownDeclarations(
        string cssText,
        IDictionary<string, StyleDeclaration> declarations) {
        int open = cssText.IndexOf('{');
        int close = cssText.LastIndexOf('}');
        if (open < 0 || close <= open) return;
        string body = StripCssCommentsOutsideStrings(cssText.Substring(open + 1, close - open - 1));
        var parsedProperties = new HashSet<string>(declarations.Keys, HtmlCssPropertyNameComparer.Instance);
        foreach (string declaration in SplitCssDeclarations(body)) {
            int separator = declaration.IndexOf(':');
            if (separator <= 0) continue;
            string propertyName = declaration.Substring(0, separator).Trim();
            if (parsedProperties.Contains(propertyName)
                || (!SupportedProperties.Contains(propertyName) && !propertyName.StartsWith("--", StringComparison.Ordinal))) continue;
            string value = declaration.Substring(separator + 1).Trim();
            value = StripTrailingImportant(value, out bool important);
            if (value.Length > 0 && IsSupportedDeclarationValue(propertyName, value)) {
                SetDeclarationInSourceOrder(declarations, propertyName, value, important);
            }
        }
    }

    private static void RemoveSyntheticAnimationName(
        string cssText,
        IDictionary<string, StyleDeclaration> declarations) {
        if (!declarations.ContainsKey("animation-name")) return;
        int open = cssText.IndexOf('{');
        int close = cssText.LastIndexOf('}');
        if (open < 0 || close <= open) return;
        foreach (string declaration in SplitCssDeclarations(StripCssCommentsOutsideStrings(cssText.Substring(open + 1, close - open - 1)))) {
            int separator = declaration.IndexOf(':');
            if (separator > 0 && string.Equals(
                declaration.Substring(0, separator).Trim(),
                "animation-name",
                StringComparison.OrdinalIgnoreCase)) return;
        }
        declarations.Remove("animation-name");
    }

    private static bool HasAuthoredDeclaration(
        OfficeIMO.Html.Css.HtmlCssQualifiedRule? ownedRule,
        string cssText,
        string propertyName) {
        if (ownedRule?.Declarations.Any(declaration => string.Equals(
                RestoreManagedDeclarationName(declaration.Name), propertyName, StringComparison.OrdinalIgnoreCase)) == true) return true;
        int open = cssText.IndexOf('{');
        int close = cssText.LastIndexOf('}');
        if (open < 0 || close <= open) return false;
        foreach (string declaration in SplitCssDeclarations(StripCssCommentsOutsideStrings(cssText.Substring(open + 1, close - open - 1)))) {
            int separator = declaration.IndexOf(':');
            if (separator > 0 && string.Equals(declaration.Substring(0, separator).Trim(), propertyName,
                    StringComparison.OrdinalIgnoreCase)) return true;
        }
        return false;
    }

    private static void RetainAuthoredProviderFallbackDeclarations(
        OfficeIMO.Html.Css.HtmlCssQualifiedRule ownedRule,
        IDictionary<string, StyleDeclaration> declarations) {
        for (int index = 0; index < ownedRule.Declarations.Count; index++) {
            OfficeIMO.Html.Css.HtmlCssDeclaration declaration = ownedRule.Declarations[index];
            string propertyName = declaration.Name.Trim();
            bool isCustomProperty = propertyName.StartsWith("--", StringComparison.Ordinal);
            if (!isCustomProperty) propertyName = propertyName.ToLowerInvariant();
            // Custom components and supported layout and image keywords can be lost by the retained
            // provider when another declaration makes the whole rule use this path.
            if (!isCustomProperty && propertyName is not ("display" or "flex" or "flex-grow" or "flex-shrink" or "flex-basis" or "float" or "float-reference" or "text-transform"
                or "object-position" or "image-orientation" or "image-resolution")) continue;
            string value = RestoreProtectedDeclarationValue(StripCssCommentsOutsideStrings(
                OfficeIMO.Html.Css.HtmlCssPropertyParser.Parse(declaration, UnboundedPropertyTokenization).AuthoredValue).Trim());
            if (!IsSupportedDeclarationValue(propertyName, value)) continue;
            var candidate = new StyleDeclaration(propertyName, value, declaration.IsImportant) { DeclarationOrder = index + 1 };
            if (declarations.TryGetValue(propertyName, out StyleDeclaration? existing)
                && existing.IsImportant && !candidate.IsImportant) continue;
            declarations[propertyName] = candidate;
        }
    }

    private static void SetDeclarationInSourceOrder(
        IDictionary<string, StyleDeclaration> declarations,
        string propertyName,
        string value,
        bool important) {
        if (declarations.TryGetValue(propertyName, out StyleDeclaration? existing)
            && existing.IsImportant
            && !important) {
            return;
        }
        declarations[propertyName] = new StyleDeclaration(propertyName, value, important);
    }
}
