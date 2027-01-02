using AngleSharp.Dom;
using AngleSharp.Html.Dom;
using System.Runtime.CompilerServices;
using System.Text.RegularExpressions;

namespace OfficeIMO.Html;

public static partial class HtmlResourcePipeline {
    private static readonly ConditionalWeakTable<string, CssKeyframesIndex> KeyframesIndexes = new();
    private static bool SelectorMatchesElementOrAncestor(string selector, IElement? useElement, CssSelectorMatcher matcher) {
        return GetElementSubstitutionRank(selector, useElement, matcher) >= 0;
    }

    private static bool ElementMatchesSelector(IElement element, string selector, CssSelectorMatcher matcher) {
        string normalized = NormalizeSelectorForQuery(selector, stripPseudoElements: false, stripStatefulPseudoClasses: true);
        if (normalized.Length == 0 || normalized.StartsWith("@", StringComparison.Ordinal)) {
            return false;
        }

        return matcher.Matches(element, normalized);
    }

    private static bool IsResolvedVarFallbackUrl(
        string css,
        int urlIndex,
        Lazy<CssVarFallbacks> fallbacks,
        CssCustomPropertyScope customPropertyDefinitions,
        IReadOnlyDictionary<IElement, int> inlineSourceOrders,
        CssSelectorMatcher matcher,
        IElement? useElement,
        IReadOnlyDictionary<IElement, HtmlComputedStyle>? computedStyles,
        HtmlResourcePipelineOptions options,
        string attributeName) {
        if (customPropertyDefinitions.IsEmpty) {
            return false;
        }

        CssVarFallback? fallback = fallbacks.Value.FindAround(urlIndex);
        if (fallback == null) {
            return false;
        }

        // The answer belongs to the variable, so the images in one fallback share it.
        return fallback.IsResolved ??= IsVariableResolved(fallback.Name, GetDeclarationSelector(css, fallback.Variable.Index));

        bool IsVariableResolved(string propertyName, string useSelector) {
            if (!customPropertyDefinitions.Resolved.TryGetValue((propertyName, useSelector), out bool isResolved)) {
                isResolved = FindWhetherResolved(propertyName, useSelector);
                customPropertyDefinitions.Resolved.Add((propertyName, useSelector), isResolved);
            }
            return isResolved;
        }

        bool FindWhetherResolved(string propertyName, string useSelector) {
            if (useElement == null && !string.Equals(attributeName, "style", StringComparison.OrdinalIgnoreCase)) {
                IReadOnlyList<IElement> matchedElements = GetElementsMatchingSelectorList(matcher, useSelector);
                if (matchedElements.Count > 0) {
                    return matchedElements.All(matchedElement => HasResolvedCustomProperty(propertyName, customPropertyDefinitions, inlineSourceOrders, matcher, matchedElement, computedStyles, options, useSelector));
                }
            }

            return HasResolvedCustomProperty(propertyName, customPropertyDefinitions, matcher, useElement, computedStyles, new CssCustomPropertyWalk(), depth: 0, useSelector: useSelector);
        }
    }

    private static bool HasResolvedCustomProperty(
        string propertyName,
        CssCustomPropertyScope customPropertyDefinitions,
        IReadOnlyDictionary<IElement, int> inlineSourceOrders,
        CssSelectorMatcher matcher,
        IElement useElement,
        IReadOnlyDictionary<IElement, HtmlComputedStyle>? computedStyles,
        HtmlResourcePipelineOptions options,
        string useSelector) {
        matcher.RecordWork();
        CssCustomPropertyScope scope = matcher.GetScope(useElement, customPropertyDefinitions, inlineSourceOrders, options);
        return HasResolvedCustomProperty(propertyName, scope, matcher, useElement, computedStyles, new CssCustomPropertyWalk(), depth: 0, useSelector: useSelector);
    }

    private static bool HasResolvedCustomProperty(
        string propertyName,
        CssCustomPropertyScope customPropertyDefinitions,
        CssSelectorMatcher matcher,
        IElement? useElement,
        IReadOnlyDictionary<IElement, HtmlComputedStyle>? computedStyles,
        CssCustomPropertyWalk walk,
        int depth,
        string useSelector = "") {
        if (depth >= MaxCustomPropertyResolutionDepth
            || !walk.Path.Add(propertyName)
            || !customPropertyDefinitions.Contains(propertyName)) {
            return false;
        }

        if (walk.TryGetResolved(propertyName, useElement, useSelector, depth, out bool resolved)) {
            walk.Path.Remove(propertyName);
            return resolved;
        }

        IReadOnlyList<CssCustomPropertyDefinition> sources = customPropertyDefinitions.Get(propertyName);
        int selectedDeclarationStart = SelectCustomPropertyDeclaration(
            propertyName, sources, useSelector, matcher, useElement, computedStyles);
        if (selectedDeclarationStart >= 0) {
            foreach (CssCustomPropertyDefinition source in sources) {
                if (source.DeclarationStart != selectedDeclarationStart || !CanSubstituteCustomProperty(source, useSelector, matcher, useElement)) {
                    continue;
                }

                if (source.IsInheritedKeyword) {
                    if (useElement?.ParentElement != null) {
                        walk.Path.Remove(propertyName);
                        resolved = HasResolvedCustomProperty(propertyName, customPropertyDefinitions, matcher, useElement.ParentElement, computedStyles, walk, depth + 1);
                        walk.Path.Add(propertyName);
                    }
                } else if (source.HasUrl) {
                    resolved = source.FallbackAlias == null
                        || !HasResolvedCustomProperty(source.FallbackAlias, customPropertyDefinitions, matcher, useElement, computedStyles, walk, depth + 1, useSelector);
                } else if (source.Aliases.Count == 0 && !source.IsCssWideInvalidatingKeyword) {
                    resolved = true;
                } else {
                    foreach (string alias in source.Aliases) {
                        if (HasResolvedCustomProperty(alias, customPropertyDefinitions, matcher, useElement, computedStyles, walk, depth + 1, useSelector)) {
                            resolved = true;
                            break;
                        }
                    }
                }

                if (resolved) {
                    break;
                }
            }
        }

        walk.Path.Remove(propertyName);
        walk.SetResolved(propertyName, useElement, useSelector, depth, resolved);
        return resolved;
    }

    private static int FindDeclarationValueEnd(string css, int start) {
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

            if (depth == 0 && (current == ';' || current == '}')) {
                return i;
            }
        }

        return css.Length;
    }

    private static bool IsAncestorSelector(string definitionSelector, string useSelector) {
        if (definitionSelector.Length == 0 || useSelector.Length <= definitionSelector.Length) {
            return false;
        }

        if (!useSelector.StartsWith(definitionSelector, StringComparison.OrdinalIgnoreCase)) {
            return false;
        }

        char next = useSelector[definitionSelector.Length];
        return IsCssWhitespace(next) || next == '>';
    }

    private static bool IsSameElementSelectorPrefix(string definitionSelector, string useSelector) {
        if (definitionSelector.Length == 0 || useSelector.Length <= definitionSelector.Length) {
            return false;
        }

        if (!useSelector.StartsWith(definitionSelector, StringComparison.OrdinalIgnoreCase)) {
            return false;
        }

        char next = useSelector[definitionSelector.Length];
        return next == '.'
            || next == '#'
            || next == '['
            || next == ':';
    }

    private static string GetDeclarationSelector(string css, int index) {
        FindPreviousCssStructuralTokens(css, index, out int blockStart, out _, out _);
        if (blockStart < 0) {
            return string.Empty;
        }
        return StructuralIndexes.GetValue(css, BuildStructuralIndex).GetSelector(css, blockStart);
    }

    private static bool IsCssReferenceForMatchingSelector(
        CssSelectorMatcher matcher,
        string attributeName,
        string css,
        int index,
        IReadOnlyDictionary<IElement, HtmlComputedStyle> computedStyles) {
        if (string.Equals(attributeName, "style", StringComparison.OrdinalIgnoreCase)) {
            return true;
        }

        // Generated boxes have a separate cascade; a DOM-selector heuristic cannot select their URLs.
        if (IsCssPageBackgroundReference(css, index)) return false;

        if (TryGetEnclosingKeyframesName(css, index, out string keyframesName, out int keyframesStart)) {
            if (!IsLastActiveKeyframesDefinition(css, keyframesName, keyframesStart)) return false;
            if (!matcher.UsedKeyframes.TryGetValue(keyframesName, out bool isUsed)) {
                isUsed = computedStyles.Values.Any(style => {
                    matcher.RecordWork();
                    return ContainsAnimationLonghandName(style.GetValue("animation-name"), keyframesName) ||
                        ContainsAnimationShorthandName(style.GetValue("animation"), keyframesName);
                });
                matcher.UsedKeyframes.Add(keyframesName, isUsed);
            }
            return isUsed;
        }

        string selector = GetDeclarationSelector(css, index);
        if (string.IsNullOrWhiteSpace(selector) || selector.TrimStart().StartsWith("@", StringComparison.Ordinal)) {
            return true;
        }

        if (!matcher.ActiveSelectorLists.TryGetValue(selector, out bool isActive)) {
            isActive = IsPotentiallyActiveSelectorList(matcher, selector);
            matcher.ActiveSelectorLists.Add(selector, isActive);
        }
        return isActive;
    }

    private static bool IsPotentiallyActiveSelectorList(CssSelectorMatcher matcher, string selector) {
        string[] selectorParts = SplitTopLevelList(selector).ToArray();
        if (selectorParts.Length == 0 || selectorParts.Any(string.IsNullOrWhiteSpace)) return false;
        bool potentiallyActive = false;
        foreach (string selectorPart in selectorParts) {
            string normalized = NormalizeSelectorForQuery(selectorPart, stripStatefulPseudoClasses: true);
            if (normalized.Length == 0) {
                if (IsBarePseudoElementSelector(selectorPart) || IsStatefulPseudoClassOnlySelector(selectorPart)) {
                    potentiallyActive = true;
                    continue;
                }

                return false;
            }

            if (!matcher.IsValid(normalized)) {
                return false;
            }

            if (matcher.IsPresent(normalized)) {
                potentiallyActive = true;
            }
        }

        return potentiallyActive;
    }

    private static bool TryGetEnclosingKeyframesName(string css, int index, out string name, out int definitionStart) {
        name = string.Empty;
        definitionStart = -1;
        if (index < 0 || index >= css.Length) return false;
        return KeyframesIndexes.GetValue(css, BuildKeyframesIndex).TryFind(index, out name, out definitionStart);
    }

    private static bool IsLastActiveKeyframesDefinition(string css, string name, int definitionStart) {
        return KeyframesIndexes.GetValue(css, BuildKeyframesIndex).IsLastActive(name, definitionStart);
    }

    private static CssKeyframesIndex BuildKeyframesIndex(string css) {
        var definitions = new List<CssKeyframesDefinition>();
        int search = 0;
        while (search < css.Length) {
            bool hasStandard = TryFindNextAtRule(css, search, "keyframes", out int standard, out int standardEnd);
            bool hasPrefixed = TryFindNextAtRule(css, search, "-webkit-keyframes", out int prefixed, out int prefixedEnd);
            int atRule = !hasStandard ? prefixed : !hasPrefixed ? standard : Math.Min(standard, prefixed);
            if (atRule < 0) break;
            int nameEnd = hasPrefixed && atRule == prefixed ? prefixedEnd : standardEnd;
            int open = FindNextTopLevelBlockStart(css, nameEnd);
            if (open < 0) break;
            int close = FindMatchingCssBrace(css, open);
            if (close < 0) break;
            string candidate = css.Substring(nameEnd, open - nameEnd).Trim();
            if (candidate.Length >= 2 && candidate[0] == candidate[candidate.Length - 1] && candidate[0] is '\'' or '"') {
                candidate = candidate.Substring(1, candidate.Length - 2);
            }
            definitions.Add(new CssKeyframesDefinition(atRule, open, close, DecodeCssEscapes(candidate).Trim()));
            search = close + 1;
        }
        if (definitions.Count == 0) return new CssKeyframesIndex(definitions, new Dictionary<string, int>(StringComparer.Ordinal));
        SourceRange[] inactive = GetInactiveCssRuleRanges(css, new HtmlResourcePipelineOptions())
            .OrderBy(range => range.Start).ToArray();
        var lastActive = new Dictionary<string, int>(StringComparer.Ordinal);
        int rangeIndex = 0;
        int coveredUntil = -1;
        foreach (CssKeyframesDefinition definition in definitions) {
            int position = definition.Open + 1;
            while (rangeIndex < inactive.Length && inactive[rangeIndex].Start <= position) {
                coveredUntil = Math.Max(coveredUntil, inactive[rangeIndex].End);
                rangeIndex++;
            }
            if (position >= coveredUntil && definition.Name.Length != 0) {
                lastActive[definition.Name] = definition.Start;
            }
        }
        return new CssKeyframesIndex(definitions, lastActive);
    }

    private readonly struct CssKeyframesDefinition {
        internal CssKeyframesDefinition(int start, int open, int close, string name) {
            Start = start;
            Open = open;
            Close = close;
            Name = name;
        }
        internal int Start { get; }
        internal int Open { get; }
        internal int Close { get; }
        internal string Name { get; }
    }

    private sealed class CssKeyframesIndex {
        private readonly IReadOnlyList<CssKeyframesDefinition> _definitions;
        private readonly IReadOnlyDictionary<string, int> _lastActive;

        internal CssKeyframesIndex(
            IReadOnlyList<CssKeyframesDefinition> definitions,
            IReadOnlyDictionary<string, int> lastActive) {
            _definitions = definitions;
            _lastActive = lastActive;
        }

        internal bool TryFind(int position, out string name, out int definitionStart) {
            int low = 0;
            int high = _definitions.Count - 1;
            int candidate = -1;
            while (low <= high) {
                int middle = low + (high - low) / 2;
                if (_definitions[middle].Open < position) {
                    candidate = middle;
                    low = middle + 1;
                } else high = middle - 1;
            }
            if (candidate >= 0 && position < _definitions[candidate].Close &&
                _definitions[candidate].Name.Length != 0) {
                name = _definitions[candidate].Name;
                definitionStart = _definitions[candidate].Start;
                return true;
            }
            name = string.Empty;
            definitionStart = -1;
            return false;
        }

        internal bool IsLastActive(string name, int definitionStart) =>
            !_lastActive.TryGetValue(name, out int lastStart) || lastStart <= definitionStart;
    }

    private static IReadOnlyList<IElement> GetElementsMatchingSelectorList(CssSelectorMatcher matcher, string selector) {
        if (string.IsNullOrWhiteSpace(selector) || selector.TrimStart().StartsWith("@", StringComparison.Ordinal)) {
            return Array.Empty<IElement>();
        }

        if (!matcher.SelectorLists.TryGetValue(selector, out IReadOnlyList<IElement>? elements)) {
            elements = SelectElementsMatchingSelectorList(matcher, selector);
            matcher.ReserveElements(elements.Count);
            matcher.SelectorLists[selector] = elements;
        }
        return elements;
    }

    private static IReadOnlyList<IElement> SelectElementsMatchingSelectorList(CssSelectorMatcher matcher, string selector) {
        string[] selectorParts = SplitTopLevelList(selector).ToArray();
        if (selectorParts.Length == 0 || selectorParts.Any(string.IsNullOrWhiteSpace)) return Array.Empty<IElement>();
        var matchedGroups = new List<IReadOnlyList<IElement>>();
        foreach (string selectorPart in selectorParts) {
            string normalized = NormalizeSelectorForQuery(selectorPart, stripStatefulPseudoClasses: true);
            if (normalized.Length == 0) {
                if (!IsBarePseudoElementSelector(selectorPart) && !IsStatefulPseudoClassOnlySelector(selectorPart)) return Array.Empty<IElement>();
                matchedGroups.Add(matcher.Select("*"));
                continue;
            }

            if (!matcher.IsValid(normalized)) return Array.Empty<IElement>();
            matchedGroups.Add(matcher.Select(normalized));
        }

        return matchedGroups.Count == 1 ? matchedGroups[0] : matchedGroups.SelectMany(matches => matches).Distinct().ToArray();
    }

    private static bool SelectorRelationshipMatches(CssSelectorMatcher matcher, string definitionSelector, string useSelector) {
        if (string.IsNullOrWhiteSpace(definitionSelector) || string.IsNullOrWhiteSpace(useSelector)) {
            return false;
        }

        string normalizedDefinition = NormalizeSelectorForQuery(definitionSelector, stripPseudoElements: false);
        string normalizedUse = NormalizeSelectorForQuery(useSelector);
        if (normalizedDefinition.Length == 0 || normalizedUse.Length == 0) {
            return false;
        }

        foreach (IElement useMatch in matcher.Select(normalizedUse)) {
            matcher.RecordWork();
            if (useMatch.ParentElement != null && matcher.GetDistance(useMatch.ParentElement, normalizedDefinition) != int.MaxValue) {
                return true;
            }
        }

        return false;
    }

    private static bool SelectorSameElementMatches(CssSelectorMatcher matcher, string definitionSelector, string useSelector) {
        if (string.IsNullOrWhiteSpace(definitionSelector) || string.IsNullOrWhiteSpace(useSelector)) {
            return false;
        }

        string normalizedDefinition = NormalizeSelectorForQuery(definitionSelector, stripPseudoElements: false);
        string normalizedUse = NormalizeSelectorForQuery(useSelector);
        if (normalizedDefinition.Length == 0 || normalizedUse.Length == 0) {
            return false;
        }

        foreach (IElement useMatch in matcher.Select(normalizedUse)) {
            if (matcher.Matches(useMatch, normalizedDefinition)) {
                return true;
            }
        }

        return false;
    }

    private static string NormalizeSelectorForQuery(string selector, bool stripPseudoElements = true, bool stripStatefulPseudoClasses = false) {
        string normalized = selector.Trim();
        int pseudoElement = stripPseudoElements ? FindPseudoElementStart(normalized) : -1;
        if (pseudoElement >= 0) {
            normalized = normalized.Substring(0, pseudoElement).TrimEnd();
        }

        if (stripStatefulPseudoClasses) {
            normalized = StripStatefulPseudoClasses(normalized).Trim();
        }

        // The provider parses and matches nested selectors recursively.
        HtmlCssProviderParsers.ThrowIfNestedTooDeeply(normalized);
        return normalized;
    }

    private static int FindPseudoElementStart(string selector) {
        int parenthesisDepth = 0;
        int bracketDepth = 0;
        char quote = '\0';
        for (int index = 0; index < selector.Length; index++) {
            char current = selector[index];
            if (current == '\\') {
                index++;
                continue;
            }
            if (quote != '\0') {
                if (current == quote) quote = '\0';
                continue;
            }
            if (current is '\'' or '"') { quote = current; continue; }
            if (current == '[') { bracketDepth++; continue; }
            if (current == ']') { bracketDepth = Math.Max(0, bracketDepth - 1); continue; }
            if (current == '(') { parenthesisDepth++; continue; }
            if (current == ')') { parenthesisDepth = Math.Max(0, parenthesisDepth - 1); continue; }
            if (current != ':' || parenthesisDepth != 0 || bracketDepth != 0) continue;
            if (index + 1 < selector.Length && selector[index + 1] == ':') return index;
            if (IsLegacyPseudoElement(selector, index + 1, "before") ||
                IsLegacyPseudoElement(selector, index + 1, "after")) return index;
        }
        return -1;
    }

    private static bool IsLegacyPseudoElement(string selector, int start, string name) {
        if (start > selector.Length - name.Length ||
            !selector.Substring(start, name.Length).Equals(name, StringComparison.OrdinalIgnoreCase)) return false;
        int end = start + name.Length;
        return end == selector.Length || !(char.IsLetterOrDigit(selector[end]) || selector[end] is '-' or '_');
    }

    private static bool IsBarePseudoElementSelector(string selector) {
        string trimmed = selector.Trim();
        return trimmed.StartsWith("::", StringComparison.Ordinal);
    }

    private static bool IsStatefulPseudoClassOnlySelector(string selector) {
        string stripped = StripStatefulPseudoClasses(selector.Trim()).Trim();
        return stripped.Length == 0;
    }

    // Counts its own levels: this reads brackets in strings and URL tokens too, which a check of the text would skip.
    private static string StripStatefulPseudoClasses(string selector, int depth = 0) {
        HtmlCssProviderParsers.ThrowIfDeeperThanSupported(depth);
        var result = new StringBuilder(selector.Length);
        for (int i = 0; i < selector.Length; i++) {
            if (selector[i] == ':' && (i + 1 >= selector.Length || selector[i + 1] != ':') &&
                TryReadPseudoClassName(selector, i + 1, out string pseudoClassName, out int nameEnd)) {
                if (IsStatefulPseudoClass(pseudoClassName)) {
                    i = nameEnd - 1;
                    continue;
                }
                if (nameEnd < selector.Length && selector[nameEnd] == '(' && IsSelectorListPseudoClass(pseudoClassName) &&
                    TryFindMatchingParenthesis(selector, nameEnd, out int closingParenthesis) &&
                    ContainsStatefulPseudoClass(selector, nameEnd + 1, closingParenthesis)) {
                    string arguments = selector.Substring(nameEnd + 1, closingParenthesis - nameEnd - 1);
                    string[] branches = SplitTopLevelList(arguments).ToArray();
                    var retained = new List<string>(branches.Length);
                    bool negation = pseudoClassName.Equals("not", StringComparison.OrdinalIgnoreCase);
                    foreach (string branch in branches) {
                        string stripped = StripStatefulPseudoClasses(branch, depth + 1).Trim();
                        if (stripped.Length != 0) retained.Add(stripped);
                        else if (!negation) retained.Add("*");
                    }
                    if (retained.Count != 0) {
                        result.Append(':').Append(pseudoClassName).Append('(')
                            .Append(string.Join(", ", retained)).Append(')');
                    }
                    i = closingParenthesis;
                    continue;
                }
            }

            result.Append(selector[i]);
        }

        return result.ToString();
    }

    private static bool IsSelectorListPseudoClass(string name) =>
        name.Equals("is", StringComparison.OrdinalIgnoreCase) ||
        name.Equals("not", StringComparison.OrdinalIgnoreCase) ||
        name.Equals("where", StringComparison.OrdinalIgnoreCase) ||
        name.Equals("has", StringComparison.OrdinalIgnoreCase);

    private static bool ContainsStatefulPseudoClass(string selector, int start, int end) {
        for (int i = start; i < end; i++) {
            if (selector[i] == ':' && (i + 1 >= end || selector[i + 1] != ':') &&
                TryReadPseudoClassName(selector, i + 1, out string name, out _) && IsStatefulPseudoClass(name)) return true;
        }
        return false;
    }

    private static bool ContainsBrowserMutableAttributeSelector(string selector) {
        char quote = '\0';
        for (int index = 0; index < selector.Length; index++) {
            char current = selector[index];
            if (quote != '\0') {
                if (current == '\\') index++;
                else if (current == quote) quote = '\0';
                continue;
            }
            if (current is '\'' or '"') {
                quote = current;
                continue;
            }
            if (current != '[') continue;
            int cursor = index + 1;
            while (cursor < selector.Length && char.IsWhiteSpace(selector[cursor])) cursor++;
            if (TryReadPseudoClassName(selector, cursor, out string name, out _)
                && string.Equals(name, "open", StringComparison.OrdinalIgnoreCase)) {
                return true;
            }
        }
        return false;
    }

    private static bool TryFindMatchingParenthesis(string selector, int opening, out int closing) {
        int depth = 0;
        char quote = '\0';
        for (int i = opening; i < selector.Length; i++) {
            char current = selector[i];
            if (quote != '\0') {
                if (current == '\\') i++;
                else if (current == quote) quote = '\0';
                continue;
            }
            if (current is '\'' or '"') quote = current;
            else if (current == '(') depth++;
            else if (current == ')' && --depth == 0) {
                closing = i;
                return true;
            }
        }
        closing = -1;
        return false;
    }

    private static bool TryReadPseudoClassName(string selector, int start, out string name, out int end) {
        int cursor = start;
        while (cursor < selector.Length) {
            if (char.IsLetterOrDigit(selector[cursor]) || selector[cursor] == '-' || selector[cursor] == '_') {
                cursor++;
                continue;
            }
            if (selector[cursor] != '\\'
                || !HtmlCssEscapeDecoder.TryDecodeEscape(selector, cursor, out _, out int consumed)
                || consumed <= 1) {
                break;
            }
            cursor += consumed;
        }

        if (cursor == start) {
            name = string.Empty;
            end = start;
            return false;
        }

        name = HtmlCssEscapeDecoder.Decode(selector.Substring(start, cursor - start));
        end = cursor;
        return true;
    }

    private static bool IsStatefulPseudoClass(string pseudoClassName) {
        switch (pseudoClassName.ToLowerInvariant()) {
            case "active":
            case "autofill":
            case "buffering":
            case "checked":
            case "current":
            case "default":
            case "disabled":
            case "enabled":
            case "focus":
            case "focus-visible":
            case "focus-within":
            case "fullscreen":
            case "hover":
            case "indeterminate":
            case "in-range":
            case "invalid":
            case "muted":
            case "open":
            case "optional":
            case "out-of-range":
            case "past":
            case "paused":
            case "placeholder-shown":
            case "playing":
            case "picture-in-picture":
            case "popover-open":
            case "read-only":
            case "read-write":
            case "required":
            case "seeking":
            case "stalled":
            case "target":
            case "user-invalid":
            case "user-valid":
            case "valid":
            case "visited":
            case "volume-locked":
                return true;
            default:
                return false;
        }
    }

}
