using AngleSharp.Dom;

namespace OfficeIMO.Html;

public static partial class HtmlResourcePipeline {
    private static IEnumerable<CssCustomPropertyDefinition> ResolveCustomPropertyUrlDefinitions(
        string propertyName,
        CssCustomPropertyScope customPropertyDefinitions,
        string useSelector,
        CssSelectorMatcher matcher,
        IElement? useElement,
        IReadOnlyDictionary<IElement, HtmlComputedStyle>? computedStyles,
        CssCustomPropertyWalk walk,
        int depth) {
        if (depth >= MaxCustomPropertyResolutionDepth
            || !walk.Path.Add(propertyName)
            || !customPropertyDefinitions.Contains(propertyName)) {
            yield break;
        }

        if (!walk.TryFollow(propertyName, useElement, useSelector, depth)) {
            walk.Path.Remove(propertyName);
            yield break;
        }

        IReadOnlyList<CssCustomPropertyDefinition> sources = customPropertyDefinitions.Get(propertyName);
        int selectedDeclarationStart = SelectCustomPropertyDeclaration(
            propertyName, sources, useSelector, matcher, useElement, computedStyles);
        if (selectedDeclarationStart < 0) {
            walk.Path.Remove(propertyName);
            yield break;
        }

        foreach (CssCustomPropertyDefinition source in sources) {
            if (source.DeclarationStart != selectedDeclarationStart || !CanSubstituteCustomProperty(source, useSelector, matcher, useElement)) {
                continue;
            }

            if (source.IsInheritedKeyword) {
                foreach (CssCustomPropertyDefinition inheritedSource in ResolveInheritedCustomPropertyUrlDefinitions(propertyName, customPropertyDefinitions, matcher, useElement, computedStyles, walk, depth)) {
                    yield return inheritedSource;
                }

                continue;
            }

            if (source.HasUrl) {
                if (source.FallbackAlias == null || !HasResolvedCustomProperty(source.FallbackAlias, customPropertyDefinitions, matcher, useElement, computedStyles, walk, depth + 1)) {
                    yield return source;
                }
            }

            foreach (string alias in source.Aliases) {
                foreach (CssCustomPropertyDefinition aliasSource in ResolveCustomPropertyUrlDefinitions(alias, customPropertyDefinitions, useSelector, matcher, useElement, computedStyles, walk, depth + 1)) {
                    yield return aliasSource;
                }
            }
        }

        walk.Path.Remove(propertyName);
    }

    private static IEnumerable<CssCustomPropertyDefinition> ResolveInheritedCustomPropertyUrlDefinitions(
        string propertyName,
        CssCustomPropertyScope customPropertyDefinitions,
        CssSelectorMatcher matcher,
        IElement? useElement,
        IReadOnlyDictionary<IElement, HtmlComputedStyle>? computedStyles,
        CssCustomPropertyWalk walk,
        int depth) {
        if (useElement?.ParentElement == null) {
            yield break;
        }

        walk.Path.Remove(propertyName);
        foreach (CssCustomPropertyDefinition inheritedSource in ResolveCustomPropertyUrlDefinitions(propertyName, customPropertyDefinitions, string.Empty, matcher, useElement.ParentElement, computedStyles, walk, depth + 1)) {
            yield return inheritedSource;
        }

        walk.Path.Add(propertyName);
    }

    private static bool CanSubstituteCustomProperty(CssCustomPropertyDefinition source, string useSelector, CssSelectorMatcher matcher, IElement? useElement) {
        string definitionSelector = source.Selector;
        if (string.IsNullOrWhiteSpace(definitionSelector)) {
            if (source.IsInline && useElement != null) {
                return GetInlineOwnerDistance(source, useElement) != int.MaxValue;
            }

            return string.IsNullOrWhiteSpace(useSelector);
        }

        if (string.Equals(definitionSelector, useSelector, StringComparison.OrdinalIgnoreCase)) {
            return true;
        }

        matcher.RecordWork(matcher.GetParts(definitionSelector).Parts.Count);
        foreach (string normalizedDefinition in matcher.GetParts(definitionSelector).Parts) {
            if (SelectorMatchesElementOrAncestor(normalizedDefinition, useElement, matcher)) {
                return true;
            }

            if (string.Equals(normalizedDefinition, ":root", StringComparison.OrdinalIgnoreCase)
                || string.Equals(normalizedDefinition, "html", StringComparison.OrdinalIgnoreCase)) {
                return true;
            }

            if (useElement != null) {
                continue;
            }

            foreach (string normalizedUse in matcher.GetParts(useSelector).Parts) {
                matcher.RecordWork();
                if (IsAncestorSelector(normalizedDefinition, normalizedUse)
                    || SelectorSameElementMatches(matcher, normalizedDefinition, normalizedUse)
                    || IsSameElementSelectorPrefix(normalizedDefinition, normalizedUse)
                    || SelectorRelationshipMatches(matcher, normalizedDefinition, normalizedUse)) {
                    return true;
                }
            }
        }

        return false;
    }

    private static int SelectCustomPropertyDeclaration(
        string propertyName,
        IReadOnlyList<CssCustomPropertyDefinition> sources,
        string useSelector,
        CssSelectorMatcher matcher,
        IElement? useElement,
        IReadOnlyDictionary<IElement, HtmlComputedStyle>? computedStyles) {
        IReadOnlyList<CssCustomPropertyDefinition> candidates = sources;
        bool hasLayeredSource = candidates.Any(source => source.IsInLayeredSheet);
        if (hasLayeredSource && useElement != null && computedStyles != null && computedStyles.TryGetValue(useElement, out HtmlComputedStyle? style)) {
            string effectiveValue = style.GetValue(propertyName).Trim();
            CssCustomPropertyDefinition[] effectiveMatches = candidates
                .Where(source => string.Equals(source.ValueText.Trim(), effectiveValue, StringComparison.Ordinal))
                .ToArray();
            if (effectiveMatches.Length != 0) candidates = effectiveMatches;
        }
        int selectedDeclarationStart = -1;
        int selectedRank = -1;
        int selectedSpecificity = -1;
        int selectedDistance = int.MaxValue;
        bool selectedImportant = false;
        foreach (CssCustomPropertyDefinition source in candidates) {
            matcher.RecordWork(matcher.GetParts(source.Selector).Parts.Count + 1);
            int rank = GetSubstitutionRank(source, useSelector, matcher, useElement);
            if (rank < 0) {
                continue;
            }

            int distance = GetElementSubstitutionDistance(source, useElement, matcher);
            int specificity = GetMatchingSelectorSpecificity(source.Selector, useSelector, matcher, useElement);
            bool sameElementCascade = rank >= 3 && selectedRank >= 3;
            if ((sameElementCascade && source.IsImportant != selectedImportant && source.IsImportant)
                || (!(sameElementCascade && source.IsImportant != selectedImportant) && rank > selectedRank)
                || (rank == selectedRank
                    && (distance < selectedDistance
                        || (distance == selectedDistance
                            && ((!selectedImportant && source.IsImportant)
                                || (source.IsImportant == selectedImportant
                                    && (specificity > selectedSpecificity
                                        || (specificity == selectedSpecificity && source.DeclarationStart >= selectedDeclarationStart)))))))) {
                selectedImportant = source.IsImportant;
                selectedRank = rank;
                selectedSpecificity = specificity;
                selectedDistance = distance;
                selectedDeclarationStart = source.DeclarationStart;
            }
        }

        return selectedRank >= 0 ? selectedDeclarationStart : -1;
    }

    private static int GetSubstitutionRank(CssCustomPropertyDefinition source, string useSelector, CssSelectorMatcher matcher, IElement? useElement) {
        string definitionSelector = source.Selector;
        if (string.IsNullOrWhiteSpace(definitionSelector)) {
            if (source.IsInline && useElement != null) {
                int inlineDistance = GetInlineOwnerDistance(source, useElement);
                if (inlineDistance == int.MaxValue) {
                    return -1;
                }

                return inlineDistance == 0 ? 4 : 2;
            }

            return string.IsNullOrWhiteSpace(useSelector) ? 3 : -1;
        }

        int best = -1;
        foreach (string normalizedDefinition in matcher.GetParts(definitionSelector).Parts) {
            bool samePseudoElementUse = useElement != null && matcher.GetParts(useSelector).Contains(normalizedDefinition);
            best = Math.Max(best, samePseudoElementUse
                ? 3
                : GetElementSubstitutionRank(normalizedDefinition, useElement, matcher));
            if (string.Equals(normalizedDefinition, ":root", StringComparison.OrdinalIgnoreCase)
                || string.Equals(normalizedDefinition, "html", StringComparison.OrdinalIgnoreCase)
                || string.Equals(normalizedDefinition, "body", StringComparison.OrdinalIgnoreCase)) {
                best = Math.Max(best, 1);
            }

            if (useElement != null) {
                continue;
            }

            foreach (string normalizedUse in matcher.GetParts(useSelector).Parts) {
                matcher.RecordWork();
                if (string.Equals(normalizedDefinition, normalizedUse, StringComparison.OrdinalIgnoreCase)) {
                    best = Math.Max(best, 3);
                } else if (SelectorSameElementMatches(matcher, normalizedDefinition, normalizedUse)) {
                    best = Math.Max(best, 3);
                } else if (IsAncestorSelector(normalizedDefinition, normalizedUse)
                    || IsSameElementSelectorPrefix(normalizedDefinition, normalizedUse)
                    || SelectorRelationshipMatches(matcher, normalizedDefinition, normalizedUse)) {
                    best = Math.Max(best, 2);
                }
            }
        }

        return best;
    }

    private static int GetElementSubstitutionRank(string definitionSelector, IElement? useElement, CssSelectorMatcher matcher) {
        if (useElement == null || string.IsNullOrWhiteSpace(definitionSelector)) {
            return -1;
        }

        int distance = matcher.GetDistance(useElement, definitionSelector);
        return distance == 0 ? 3 : distance == int.MaxValue ? -1 : 2;
    }

    private static int GetElementSubstitutionDistance(CssCustomPropertyDefinition source, IElement? useElement, CssSelectorMatcher matcher) {
        if (source.IsInline) {
            return GetInlineOwnerDistance(source, useElement);
        }

        string definitionSelector = source.Selector;
        if (useElement == null || string.IsNullOrWhiteSpace(definitionSelector)) {
            return int.MaxValue;
        }

        int best = int.MaxValue;
        foreach (string definitionPart in matcher.GetParts(definitionSelector).Parts) {
            best = Math.Min(best, matcher.GetDistance(useElement, definitionPart));
        }

        return best;
    }

    private static int GetInlineOwnerDistance(CssCustomPropertyDefinition source, IElement? useElement) {
        if (!source.IsInline || source.SourceOwner == null || useElement == null) {
            return int.MaxValue;
        }

        int distance = 0;
        for (IElement? current = useElement; current != null; current = current.ParentElement, distance++) {
            if (ReferenceEquals(current, source.SourceOwner)) {
                return distance;
            }
        }

        return int.MaxValue;
    }

    private static int GetMatchingSelectorSpecificity(string definitionSelector, string useSelector, CssSelectorMatcher matcher, IElement? useElement) {
        int best = -1;
        foreach (string normalizedDefinition in matcher.GetParts(definitionSelector).Parts) {
            if (normalizedDefinition.Length == 0) {
                continue;
            }

            bool matches = SelectorMatchesElementOrAncestor(normalizedDefinition, useElement, matcher)
                || string.Equals(normalizedDefinition, ":root", StringComparison.OrdinalIgnoreCase)
                || string.Equals(normalizedDefinition, "html", StringComparison.OrdinalIgnoreCase)
                || string.Equals(normalizedDefinition, "body", StringComparison.OrdinalIgnoreCase);
            if (!matches) {
                if (useElement != null) {
                    continue;
                }

                foreach (string normalizedUse in matcher.GetParts(useSelector).Parts) {
                    matcher.RecordWork();
                    if (string.Equals(normalizedDefinition, normalizedUse, StringComparison.OrdinalIgnoreCase)
                        || SelectorSameElementMatches(matcher, normalizedDefinition, normalizedUse)
                        || IsAncestorSelector(normalizedDefinition, normalizedUse)
                        || IsSameElementSelectorPrefix(normalizedDefinition, normalizedUse)
                        || SelectorRelationshipMatches(matcher, normalizedDefinition, normalizedUse)) {
                        matches = true;
                        break;
                    }
                }
            }

            if (matches) {
                best = Math.Max(best, CalculateSelectorSpecificity(normalizedDefinition));
            }
        }

        return best;
    }

    private static int CalculateSelectorSpecificity(string selector, int depth = 0) {
        HtmlCssProviderParsers.ThrowIfDeeperThanSupported(depth);
        int ids = 0;
        int classesAttributesAndPseudoClasses = 0;
        int elements = 0;
        bool inAttribute = false;
        for (int i = 0; i < selector.Length; i++) {
            char current = selector[i];
            if (current == '[') {
                inAttribute = true;
                classesAttributesAndPseudoClasses++;
                continue;
            }

            if (current == ']') {
                inAttribute = false;
                continue;
            }

            if (inAttribute) {
                continue;
            }

            if (current == '#') {
                ids++;
                i = SkipCssIdentifier(selector, i + 1);
            } else if (current == '.') {
                classesAttributesAndPseudoClasses++;
                i = SkipCssIdentifier(selector, i + 1);
            } else if (current == ':') {
                if (i + 1 < selector.Length && selector[i + 1] == ':') {
                    elements++;
                    i = SkipCssIdentifier(selector, i + 2);
                } else {
                    if (TryReadPseudoClassName(selector, i + 1, out string pseudoClassName, out int nameEnd)) {
                        if (nameEnd < selector.Length && selector[nameEnd] == '(') {
                            int close = FindMatchingCssParenthesis(selector, nameEnd);
                            if (close > nameEnd) {
                                string argument = selector.Substring(nameEnd + 1, close - nameEnd - 1);
                                if (string.Equals(pseudoClassName, "where", StringComparison.OrdinalIgnoreCase)) {
                                    i = close;
                                    continue;
                                }

                                if (string.Equals(pseudoClassName, "is", StringComparison.OrdinalIgnoreCase)
                                    || string.Equals(pseudoClassName, "not", StringComparison.OrdinalIgnoreCase)
                                    || string.Equals(pseudoClassName, "has", StringComparison.OrdinalIgnoreCase)) {
                                    int argumentSpecificity = MaxSelectorSpecificity(argument, depth + 1);
                                    ids += argumentSpecificity / 10000;
                                    classesAttributesAndPseudoClasses += (argumentSpecificity % 10000) / 100;
                                    elements += argumentSpecificity % 100;
                                    i = close;
                                    continue;
                                }

                                classesAttributesAndPseudoClasses++;
                                i = close;
                                continue;
                            }
                        }

                        classesAttributesAndPseudoClasses++;
                        i = nameEnd - 1;
                        continue;
                    }

                    classesAttributesAndPseudoClasses++;
                    i = SkipCssIdentifier(selector, i + 1);
                }
            } else if (IsSelectorElementStart(selector, i)) {
                elements++;
                i = SkipCssIdentifier(selector, i);
            }
        }

        return (ids * 10000) + (classesAttributesAndPseudoClasses * 100) + elements;
    }

    private static int MaxSelectorSpecificity(string selectorList, int depth) {
        int max = 0;
        foreach (string selector in SplitTopLevelList(selectorList)) {
            int specificity = CalculateSelectorSpecificity(selector, depth);
            if (specificity > max) {
                max = specificity;
            }
        }

        return max;
    }

    private static int SkipCssIdentifier(string selector, int start) {
        int cursor = start;
        while (cursor < selector.Length && (IsCssIdentifierCharacter(selector[cursor]) || selector[cursor] == '\\')) {
            cursor++;
        }

        return Math.Max(start, cursor) - 1;
    }

    private static bool IsSelectorElementStart(string selector, int index) {
        char current = selector[index];
        if (!char.IsLetter(current) && current != '*') {
            return false;
        }

        if (current == '*') {
            return false;
        }

        if (index > 0) {
            char previous = selector[index - 1];
            if (previous == '#'
                || previous == '.'
                || previous == ':'
                || previous == '-'
                || previous == '_'
                || char.IsLetterOrDigit(previous)) {
                return false;
            }
        }

        return true;
    }

}
