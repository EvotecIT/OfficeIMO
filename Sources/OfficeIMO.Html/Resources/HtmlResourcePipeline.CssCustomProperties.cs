using AngleSharp.Dom;
using AngleSharp.Html.Dom;
using System.Text.RegularExpressions;

namespace OfficeIMO.Html;

public static partial class HtmlResourcePipeline {
    private static Dictionary<string, List<CssCustomPropertyDefinition>> ExtractDocumentCustomPropertyDefinitions(IHtmlDocument document, HtmlResourcePipelineOptions options) {
        var definitions = new Dictionary<string, List<CssCustomPropertyDefinition>>(StringComparer.Ordinal);
        int sourceOrderBase = 0;
        foreach (IElement styleElement in document.QuerySelectorAll("style")) {
            string css = HtmlStyleElementText.Read(styleElement);
            if (!IsCssStyleElement(styleElement) || !IsApplicableMedia(styleElement.GetAttribute("media") ?? string.Empty, options) || string.IsNullOrWhiteSpace(css)) {
                sourceOrderBase += css.Length + 1;
                continue;
            }

            css = MaskCssComments(css);
            MergeCustomPropertyDefinitionsInto(definitions, ExtractCustomPropertyDefinitions(css, GetInactiveCssRuleRanges(css, options), sourceOrderBase, isInline: false, sourceOwner: styleElement));
            sourceOrderBase += css.Length + 1;
        }

        return definitions;
    }

    private static int GetDocumentCssSourceOrder(IHtmlDocument document) {
        int sourceOrder = 0;
        foreach (IElement styleElement in document.QuerySelectorAll("style")) {
            sourceOrder += HtmlStyleElementText.Read(styleElement).Length + 1;
        }

        return sourceOrder;
    }

    private static Dictionary<IElement, int> GetInlineStyleSourceOrders(IHtmlDocument document, int sourceOrderBase) {
        var sourceOrders = new Dictionary<IElement, int>();
        int sourceOrder = sourceOrderBase;
        foreach (IElement element in document.QuerySelectorAll("[style]")) {
            sourceOrders[element] = sourceOrder;
            sourceOrder += (element.GetAttribute("style") ?? string.Empty).Length + 1;
        }

        return sourceOrders;
    }

    private static Dictionary<string, List<CssCustomPropertyDefinition>> ExtractInlineCustomPropertyDefinitions(IElement element, IReadOnlyDictionary<IElement, int> inlineSourceOrders, HtmlResourcePipelineOptions options, bool includeSelf) {
        var definitions = new Dictionary<string, List<CssCustomPropertyDefinition>>(StringComparer.Ordinal);
        for (IElement? current = includeSelf ? element : element.ParentElement; current != null; current = current.ParentElement) {
            string style = current.GetAttribute("style") ?? string.Empty;
            if (style.Length == 0 || !inlineSourceOrders.TryGetValue(current, out int sourceOrderBase)) {
                continue;
            }

            string css = MaskCssComments(style);
            MergeCustomPropertyDefinitionsInto(definitions, ExtractCustomPropertyDefinitions(css, GetInactiveCssRuleRanges(css, options), sourceOrderBase, isInline: true, sourceOwner: current));
        }

        return definitions;
    }

    private static Dictionary<string, List<CssCustomPropertyDefinition>> ExtractCustomPropertyDefinitions(string css, IReadOnlyList<SourceRange> inactiveMediaRanges, int sourceOrderBase, bool isInline, IElement? sourceOwner) {
        var definitions = new Dictionary<string, List<CssCustomPropertyDefinition>>(StringComparer.Ordinal);
        CssValueReferences? references = null;
        foreach (Match match in CssCustomPropertyDeclarationExpression.Matches(css)) {
            string propertyName = DecodeCssEscapes(match.Groups["name"].Value);
            int declarationStart = match.Index;
            int valueStart = css.IndexOf(':', declarationStart);
            if (IsInsideCssString(css, declarationStart)
                || IsInRanges(declarationStart, inactiveMediaRanges)
                || valueStart < 0
                || GetCssDeclarationPropertyName(css, valueStart + 1) != propertyName) {
                continue;
            }

            int valueEnd = FindDeclarationValueEnd(css, valueStart + 1);
            string selector = GetDeclarationSelector(css, declarationStart);
            bool isImportant = IsImportantDeclarationValue(css, valueStart + 1, valueEnd);
            string valueText = GetCustomPropertyValueText(css, valueStart + 1, valueEnd);
            references ??= new CssValueReferences(css);
            List<string> aliases = ExtractCustomPropertyAliases(css, references, valueStart + 1, valueEnd);
            bool addedUrl = false;
            for (int position = references.FirstUrl(valueStart); position < references.Urls.Count; position++) {
                Match urlMatch = references.Urls[position];
                if (urlMatch.Index >= valueEnd) break;
                if (!IsValidCssUrlMatch(css, urlMatch) ||
                    !IsCssFunctionNameAt(css, urlMatch.Index, "url") || IsInsideCssString(css, urlMatch.Index)) {
                    continue;
                }

                string? fallbackAlias = TryGetVarFallbackAlias(css, references, valueStart + 1, valueEnd, urlMatch.Index);
                AddCustomPropertyDefinition(definitions, propertyName, DecodeCssEscapes(urlMatch.Groups["url"].Value.Trim().Trim('\'', '"')), selector, sourceOrderBase + declarationStart, declarationStart, isImportant, aliases, isInline, sourceOwner, valueText, fallbackAlias);
                addedUrl = true;
            }

            foreach (CssStringUrlReference reference in references.ImageSetUrls) {
                if (reference.Start < valueStart || reference.Start >= valueEnd) {
                    continue;
                }

                string? fallbackAlias = TryGetVarFallbackAlias(css, references, valueStart + 1, valueEnd, reference.Start);
                AddCustomPropertyDefinition(definitions, propertyName, DecodeCssEscapes(reference.Source), selector, sourceOrderBase + declarationStart, declarationStart, isImportant, aliases, isInline, sourceOwner, valueText, fallbackAlias);
                addedUrl = true;
            }

            if (!addedUrl) {
                AddCustomPropertyDefinition(definitions, propertyName, string.Empty, selector, sourceOrderBase + declarationStart, declarationStart, isImportant, aliases, isInline, sourceOwner, valueText, fallbackAlias: null);
            }
        }

        return definitions;
    }

    /// <summary>
    /// The url(), var() and image-set() references of one style text in source order, found once so that a
    /// stylesheet with many custom properties is not searched again for each of them.
    /// </summary>
    private sealed class CssValueReferences {
        internal CssValueReferences(string css) {
            Urls = CssUrlExpression.Matches(css).Cast<Match>().ToList();
            Vars = CssVarExpression.Matches(css).Cast<Match>().ToList();
            ImageSetUrls = ExtractImageSetStringUrls(css).ToList();
        }

        internal List<Match> Urls { get; }
        internal List<Match> Vars { get; }
        internal List<CssStringUrlReference> ImageSetUrls { get; }

        internal int FirstUrl(int start) => FirstAtOrAfter(Urls, start);
        internal int FirstVar(int start) => FirstAtOrAfter(Vars, start);

        private static int FirstAtOrAfter(List<Match> matches, int start) {
            int low = 0, high = matches.Count;
            while (low < high) {
                int middle = low + (high - low) / 2;
                if (matches[middle].Index < start) low = middle + 1;
                else high = middle;
            }
            return low;
        }
    }

    private static List<string> ExtractCustomPropertyAliases(string css, CssValueReferences references, int valueStart, int valueEnd) {
        var aliases = new List<string>();
        for (int position = references.FirstVar(valueStart); position < references.Vars.Count; position++) {
            Match varMatch = references.Vars[position];
            if (varMatch.Index >= valueEnd) break;
            if (!IsCssFunctionNameAt(css, varMatch.Index, "var")
                || IsInsideCssString(css, varMatch.Index)) {
                continue;
            }

            string alias = DecodeCssEscapes(varMatch.Groups["name"].Value);
            if (!aliases.Contains(alias, StringComparer.Ordinal)) {
                aliases.Add(alias);
            }
        }

        return aliases;
    }

    private static string GetCustomPropertyValueText(string css, int valueStart, int valueEnd) {
        string value = css.Substring(valueStart, Math.Max(0, valueEnd - valueStart)).Trim();
        int important = value.LastIndexOf("!important", StringComparison.OrdinalIgnoreCase);
        if (important >= 0 && string.IsNullOrWhiteSpace(value.Substring(important + 10))) {
            value = value.Substring(0, important).TrimEnd();
        }

        return DecodeCssEscapes(value).Trim();
    }

    private static string? TryGetVarFallbackAlias(string css, CssValueReferences references, int valueStart, int valueEnd, int urlIndex) {
        for (int position = references.FirstVar(valueStart); position < references.Vars.Count; position++) {
            Match varMatch = references.Vars[position];
            if (varMatch.Index >= valueEnd || varMatch.Index >= urlIndex) break;
            if (!IsCssFunctionNameAt(css, varMatch.Index, "var")
                || IsInsideCssString(css, varMatch.Index)) {
                continue;
            }

            int open = css.IndexOf('(', varMatch.Index);
            if (open < 0) {
                continue;
            }

            int close = FindMatchingCssParenthesis(css, open);
            if (close < 0 || close > valueEnd || urlIndex >= close) {
                continue;
            }

            int comma = FindTopLevelComma(css, open + 1, close);
            if (comma >= 0 && urlIndex > comma) {
                return DecodeCssEscapes(varMatch.Groups["name"].Value);
            }
        }

        return null;
    }

    private static bool IsImportantDeclarationValue(string css, int valueStart, int valueEnd) {
        int index = valueEnd - 1;
        while (index >= valueStart && IsCssWhitespace(css[index])) {
            index--;
        }

        const string Important = "important";
        if (index - Important.Length + 1 < valueStart) {
            return false;
        }

        string suffix = css.Substring(index - Important.Length + 1, Important.Length);
        if (!string.Equals(suffix, Important, StringComparison.OrdinalIgnoreCase)) {
            return false;
        }

        index -= Important.Length;
        while (index >= valueStart && IsCssWhitespace(css[index])) {
            index--;
        }

        return index >= valueStart && css[index] == '!';
    }

    private static Dictionary<string, List<CssCustomPropertyDefinition>> CloneCustomPropertyDefinitions(IReadOnlyDictionary<string, List<CssCustomPropertyDefinition>> definitions) {
        var clone = new Dictionary<string, List<CssCustomPropertyDefinition>>(StringComparer.Ordinal);
        MergeCustomPropertyDefinitionsInto(clone, definitions);
        return clone;
    }

    private static Dictionary<string, List<CssCustomPropertyDefinition>> MergeCustomPropertyDefinitions(
        IReadOnlyDictionary<string, List<CssCustomPropertyDefinition>> first,
        IReadOnlyDictionary<string, List<CssCustomPropertyDefinition>> second) {
        Dictionary<string, List<CssCustomPropertyDefinition>> merged = CloneCustomPropertyDefinitions(first);
        MergeCustomPropertyDefinitionsInto(merged, second);
        return merged;
    }

    private static void MergeCustomPropertyDefinitionsInto(
        IDictionary<string, List<CssCustomPropertyDefinition>> target,
        IReadOnlyDictionary<string, List<CssCustomPropertyDefinition>> source) {
        foreach (KeyValuePair<string, List<CssCustomPropertyDefinition>> pair in source) {
            if (!target.TryGetValue(pair.Key, out List<CssCustomPropertyDefinition>? values)) {
                values = new List<CssCustomPropertyDefinition>();
                target[pair.Key] = values;
            }

            values.AddRange(pair.Value);
        }
    }

    private static List<SourceRange> GetInactiveCssRuleRanges(
        string css,
        HtmlResourcePipelineOptions options,
        bool includePotentialResponsiveScreenMedia = false,
        bool includeProvenanceImageSupports = false) {
        List<SourceRange> ranges = GetInactiveMediaRanges(css, options, includePotentialResponsiveScreenMedia);
        ranges.AddRange(GetInactiveSupportsRanges(css, includeProvenanceImageSupports));
        return ranges;
    }

    private static List<SourceRange> GetInactiveMediaRanges(
        string css,
        HtmlResourcePipelineOptions options,
        bool includePotentialResponsiveScreenMedia) {
        var ranges = new List<SourceRange>();
        int index = 0;
        while (index < css.Length) {
            if (!TryFindNextAtRule(css, index, "media", out int mediaStart, out int mediaNameEnd)) {
                break;
            }

            int preludeStart = mediaNameEnd;
            int open = FindNextTopLevelBlockStart(css, preludeStart);
            if (open < 0) {
                break;
            }

            int close = FindMatchingCssBrace(css, open);
            if (close <= open) {
                break;
            }

            string mediaText = css.Substring(preludeStart, open - preludeStart).Trim();
            bool applies = IsApplicableMedia(mediaText, options) ||
                includePotentialResponsiveScreenMedia &&
                options.MediaContext == HtmlCssMediaContext.Screen &&
                HtmlComputedStyleEngine.IsPotentiallyApplicableScreenMedia(mediaText, options.MediaFeatures);
            if (!applies) {
                ranges.Add(new SourceRange(open + 1, close));
                index = close + 1;
            } else {
                index = open + 1;
            }
        }

        return ranges;
    }

    private static List<SourceRange> GetInactiveSupportsRanges(string css, bool includeProvenanceImageSupports) {
        var ranges = new List<SourceRange>();
        int index = 0;
        while (index < css.Length) {
            if (!TryFindNextAtRule(css, index, "supports", out int supportsStart, out int supportsNameEnd)) {
                break;
            }

            int preludeStart = supportsNameEnd;
            int open = FindNextTopLevelBlockStart(css, preludeStart);
            if (open < 0) {
                break;
            }

            int close = FindMatchingCssBrace(css, open);
            if (close <= open) {
                break;
            }

            string conditionText = css.Substring(preludeStart, open - preludeStart).Trim();
            bool applies = includeProvenanceImageSupports
                ? HtmlComputedStyleEngine.IsApplicableProvenanceSupports(conditionText)
                : HtmlComputedStyleEngine.IsApplicableSupports(conditionText);
            if (!applies) {
                ranges.Add(new SourceRange(open + 1, close));
                index = close + 1;
            } else {
                index = open + 1;
            }
        }

        return ranges;
    }

    internal static bool HasUnknownSupportsCondition(string css) {
        int index = 0;
        while (index < css.Length) {
            if (!TryFindNextAtRule(css, index, "supports", out int supportsStart, out int supportsNameEnd)) return false;

            int preludeStart = supportsNameEnd;
            int open = FindNextTopLevelBlockStart(css, preludeStart);
            if (open < 0) return false;
            int close = FindMatchingCssBrace(css, open);
            if (close <= open) return false;

            string conditionText = css.Substring(preludeStart, open - preludeStart).Trim();
            if (!HtmlComputedStyleEngine.TryEvaluateSupports(conditionText, out _)) return true;
            index = open + 1;
        }
        return false;
    }

    internal static bool HasUnknownMediaCondition(string css) {
        int index = 0;
        while (index < css.Length) {
            if (!TryFindNextAtRule(css, index, "media", out int mediaStart, out int mediaNameEnd)) return false;

            int preludeStart = mediaNameEnd;
            int open = FindNextTopLevelBlockStart(css, preludeStart);
            if (open < 0) return false;
            int close = FindMatchingCssBrace(css, open);
            if (close <= open) return false;

            string conditionText = css.Substring(preludeStart, open - preludeStart).Trim();
            if (HtmlComputedStyleEngine.HasUnknownMediaFeature(conditionText)) return true;
            index = open + 1;
        }
        return false;
    }

    internal static bool HasCssImportAtRule(string css) =>
        ExtractCssImports(css ?? string.Empty).Any();

    internal static bool HasEnvironmentDependentComputedStyle(string css) {
        string source = css ?? string.Empty;
        if (TryFindNextAtRule(source, 0, "media", out _, out _)) return true;
        if (TryFindNextAtRule(source, 0, "container", out _, out _)) return true;
        if (TryFindNextAtRule(source, 0, "keyframes", out _, out _)
            || TryFindNextAtRule(source, 0, "-webkit-keyframes", out _, out _)
            || TryFindNextAtRule(source, 0, "starting-style", out _, out _)) return true;
        string masked = MaskCssComments(source);
        if (ContainsStatefulPseudoClass(masked, 0, masked.Length)) return true;
        if (ContainsBrowserMutableAttributeSelector(masked)) return true;
        return ExtractCssImports(source).Any(import => HasCssImportMediaCondition(import.ConditionText));
    }

    internal static bool HasUnmodeledScopeAtRule(string css) =>
        TryFindNextAtRule(css ?? string.Empty, 0, "scope", out _, out _);

    internal static bool HasUnmodeledCompositingDeclaration(string css) {
        string masked = MaskCssComments(css ?? string.Empty);
        for (int index = 0; index < masked.Length; index++) {
            if (masked[index] != ':' || IsInsideCssString(masked, index)) continue;
            string propertyName = GetCssDeclarationPropertyName(masked, index + 1);
            if (propertyName is "mix-blend-mode" or "background-blend-mode" or "text-shadow"
                or "filter" or "-webkit-filter"
                or "backdrop-filter" or "-webkit-backdrop-filter"
                or "background-clip" or "-webkit-background-clip") {
                int valueEnd = FindDeclarationValueEnd(masked, index + 1);
                string value = DecodeCssEscapes(masked.Substring(index + 1, valueEnd - index - 1)).Trim();
                int important = value.LastIndexOf("!important", StringComparison.OrdinalIgnoreCase);
                if (important >= 0 && string.IsNullOrWhiteSpace(value.Substring(important + "!important".Length))) {
                    value = value.Substring(0, important).TrimEnd();
                }
                if (propertyName.EndsWith("background-clip", StringComparison.Ordinal)) {
                    if (value.Split(',').Any(layer =>
                            string.Equals(layer.Trim(), "text", StringComparison.OrdinalIgnoreCase))) return true;
                    continue;
                }
                string noEffectValue = propertyName.EndsWith("blend-mode", StringComparison.Ordinal) ? "normal" : "none";
                if (!string.Equals(value, noEffectValue, StringComparison.OrdinalIgnoreCase)) return true;
            }
        }
        return false;
    }

    internal static bool HasUnmodeledGlyphScalingDeclaration(string css) {
        string masked = MaskCssComments(css ?? string.Empty);
        for (int index = 0; index < masked.Length; index++) {
            if (masked[index] != ':' || IsInsideCssString(masked, index)) continue;
            if (GetCssDeclarationPropertyName(masked, index + 1) is not "zoom" and not "scale") continue;
            int valueEnd = FindDeclarationValueEnd(masked, index + 1);
            string value = DecodeCssEscapes(masked.Substring(index + 1, valueEnd - index - 1)).Trim();
            int important = value.LastIndexOf("!important", StringComparison.OrdinalIgnoreCase);
            if (important >= 0 && string.IsNullOrWhiteSpace(value.Substring(important + "!important".Length))) {
                value = value.Substring(0, important).TrimEnd();
            }
            if (value.Length > 0
                && !string.Equals(value, "normal", StringComparison.OrdinalIgnoreCase)
                && !string.Equals(value, "1", StringComparison.OrdinalIgnoreCase)
                && !string.Equals(value, "100%", StringComparison.OrdinalIgnoreCase)) return true;
        }
        return false;
    }

    internal static bool HasUnmodeledCascadeResetDeclaration(string css) {
        string masked = MaskCssComments(css ?? string.Empty);
        for (int index = 0; index < masked.Length; index++) {
            if (masked[index] != ':' || IsInsideCssString(masked, index)) continue;
            if (GetCssDeclarationPropertyName(masked, index + 1) != "all") continue;
            int valueEnd = FindDeclarationValueEnd(masked, index + 1);
            if (!string.IsNullOrWhiteSpace(masked.Substring(index + 1, valueEnd - index - 1))) return true;
        }
        return false;
    }

    private static bool HasCssImportMediaCondition(string conditionText) {
        string remaining = conditionText.Trim();
        while (remaining.Length > 0) {
            if (TryConsumeCssImportFunctionCondition(remaining, "layer", out _, out string afterLayer)) {
                remaining = afterLayer.TrimStart();
                continue;
            }
            if (StartsWithCssIdentifier(remaining, "layer")) {
                remaining = remaining.Substring("layer".Length).TrimStart();
                continue;
            }
            if (TryConsumeCssImportFunctionCondition(remaining, "supports", out _, out string afterSupports)) {
                remaining = afterSupports.TrimStart();
                continue;
            }
            break;
        }
        return remaining.Length > 0;
    }

    private static int FindNextTopLevelBlockStart(string css, int start) {
        int depth = 0;
        char quote = '\0';
        for (int i = start; i < css.Length; i++) {
            char current = css[i];
            if (quote != '\0') {
                if (current == quote && !IsEscaped(css, i)) {
                    quote = '\0';
                }

                continue;
            }

            if (current == '"' || current == '\'') {
                quote = current;
                continue;
            }

            if (current == '(') {
                depth++;
                continue;
            }

            if (current == ')') {
                depth = Math.Max(0, depth - 1);
                continue;
            }

            if (depth == 0) {
                if (current == '{') {
                    return i;
                }

                if (current == ';') {
                    return -1;
                }
            }
        }

        return -1;
    }

    private static int FindMatchingCssBrace(string css, int open) {
        int depth = 0;
        char quote = '\0';
        for (int i = open; i < css.Length; i++) {
            char current = css[i];
            if (quote != '\0') {
                if (current == quote && !IsEscaped(css, i)) {
                    quote = '\0';
                }

                continue;
            }

            if (current == '"' || current == '\'') {
                quote = current;
                continue;
            }

            if (current == '{') {
                depth++;
                continue;
            }

            if (current == '}') {
                depth--;
                if (depth == 0) {
                    return i;
                }
            }
        }

        return -1;
    }

    private static void AddCustomPropertyDefinition(IDictionary<string, List<CssCustomPropertyDefinition>> definitions, string propertyName, string source, string selector, int declarationStart, int localDeclarationStart, bool isImportant, IReadOnlyList<string> aliases, bool isInline, IElement? sourceOwner, string valueText, string? fallbackAlias) {
        if (!definitions.TryGetValue(propertyName, out List<CssCustomPropertyDefinition>? values)) {
            values = new List<CssCustomPropertyDefinition>();
            definitions[propertyName] = values;
        }

        values.Add(new CssCustomPropertyDefinition(source, selector, declarationStart, localDeclarationStart, !string.IsNullOrWhiteSpace(source), isImportant, aliases, isInline, sourceOwner, valueText, fallbackAlias));
    }

    private static void AddUsedCustomPropertyUrls(
        HtmlResourceManifest manifest,
        IElement element,
        string attributeName,
        string css,
        IReadOnlyDictionary<string, List<CssCustomPropertyDefinition>> customPropertyDefinitions,
        IReadOnlyDictionary<IElement, int> inlineSourceOrders,
        IReadOnlyDictionary<IElement, HtmlComputedStyle> computedStyles,
        IReadOnlyList<SourceRange> inactiveRanges,
        Uri? baseUri,
        HtmlResourcePipelineOptions options,
        IHtmlDocument? document,
        IElement? useElement) {
        if (customPropertyDefinitions.Count == 0) {
            return;
        }

        foreach (Match match in CssVarExpression.Matches(css)) {
            string propertyName = DecodeCssEscapes(match.Groups["name"].Value);
            if (IsInRanges(match.Index, inactiveRanges)
                || !IsCssFunctionNameAt(css, match.Index, "var")
                || IsInsideCssString(css, match.Index)) {
                continue;
            }

            HtmlResourceKind kind = ClassifyCssUrl(css, match.Index);
            if (kind == HtmlResourceKind.Other) {
                continue;
            }

            string useSelector = GetDeclarationSelector(css, match.Index);
            if (!IsCssReferenceForMatchingSelector(document, attributeName, css, match.Index, computedStyles)) {
                continue;
            }

            var addedSources = new HashSet<string>(StringComparer.Ordinal);
            if (document != null && useElement == null && !string.Equals(attributeName, "style", StringComparison.OrdinalIgnoreCase)) {
                IElement[] matchedElements = GetElementsMatchingSelectorList(document, useSelector).ToArray();
                if (matchedElements.Length > 0) {
                    foreach (IElement matchedElement in matchedElements) {
                        Dictionary<string, List<CssCustomPropertyDefinition>> inlineDefinitions = ExtractInlineCustomPropertyDefinitions(matchedElement, inlineSourceOrders, options, includeSelf: true);
                        Dictionary<string, List<CssCustomPropertyDefinition>> mergedDefinitions = inlineDefinitions.Count == 0
                            ? CloneCustomPropertyDefinitions(customPropertyDefinitions)
                            : MergeCustomPropertyDefinitions(customPropertyDefinitions, inlineDefinitions);
                        foreach (CssCustomPropertyDefinition source in ResolveCustomPropertyUrlDefinitions(propertyName, mergedDefinitions, useSelector, document, matchedElement, computedStyles, new HashSet<string>(StringComparer.Ordinal), depth: 0)) {
                            if (!IsFragmentOnlyReference(source.Source) && addedSources.Add(source.Source)) {
                                AddRaw(manifest, kind, element, attributeName + "-var-url", source.Source, baseUri, options);
                            }
                        }
                    }

                    continue;
                }
            }

            foreach (CssCustomPropertyDefinition source in ResolveCustomPropertyUrlDefinitions(propertyName, customPropertyDefinitions, useSelector, document, useElement, computedStyles, new HashSet<string>(StringComparer.Ordinal), depth: 0)) {
                if (!IsFragmentOnlyReference(source.Source) && addedSources.Add(source.Source)) {
                    AddRaw(manifest, kind, element, attributeName + "-var-url", source.Source, baseUri, options);
                }
            }
        }
    }

}
