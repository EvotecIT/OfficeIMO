using AngleSharp.Dom;

namespace OfficeIMO.Html;

public static partial class HtmlComputedStyleEngine {
    private static SelectorCandidateKey GetSelectorCandidateKey(string selector) {
        if (TryParsePseudoElementSelector(selector, out string hostSelector, out _)) selector = hostSelector;
        int start = FindRightmostCompoundStart(selector);
        string compound = selector.Substring(start).Trim();
        if (compound.Length == 0) return new SelectorCandidateKey(SelectorCandidateKind.Universal, string.Empty);

        string id = FindTopLevelSimpleToken(compound, '#');
        if (id.Length > 0) return new SelectorCandidateKey(SelectorCandidateKind.Id, id);
        string className = FindTopLevelSimpleToken(compound, '.');
        if (className.Length > 0) return new SelectorCandidateKey(SelectorCandidateKind.Class, className);

        int length = ReadSimpleIdentifier(compound, 0);
        if (length > 0 && IsCandidateTokenBoundary(compound, length)) {
            return new SelectorCandidateKey(SelectorCandidateKind.Tag, compound.Substring(0, length));
        }

        return new SelectorCandidateKey(SelectorCandidateKind.Universal, string.Empty);
    }

    /// <summary>
    /// Whether the elements a rewritten shadow selector styles are the host or slotted nodes, which belong to another
    /// tree. In <c>:host .item</c>, <c>:not(:host)</c> or <c>:is(:host, .item)</c> they are, or include, elements of the shadow tree.
    /// The last one applies to the shadow tree only, which is a documented limit.
    /// </summary>
    private static bool StylesHostOrSlotted(string selector, int depth = 0) {
        string trimmed = selector.Trim();
        string subject = trimmed.Substring(FindRightmostCompoundStart(trimmed));
        if (HtmlShadowScope.StartsWithMark(subject)) return true;
        int open = subject.StartsWith(":is(", StringComparison.OrdinalIgnoreCase) ? 3 : subject.StartsWith(":where(", StringComparison.OrdinalIgnoreCase) ? 6 : -1;
        int close = open < 0 || depth > 8 ? -1 : HtmlRenderCssValues.FindMatchingParenthesis(subject, open);
        return close > open + 1 && SplitSelectorList(subject.Substring(open + 1, close - open - 1)).All(item => StylesHostOrSlotted(item, depth + 1));
    }

    private static int FindRightmostCompoundStart(string selector) {
        int squareDepth = 0;
        int parenthesisDepth = 0;
        char quote = '\0';
        int start = 0;
        for (int index = 0; index < selector.Length; index++) {
            char current = selector[index];
            if (quote != '\0') {
                if (current == quote && !IsEscaped(selector, index)) quote = '\0';
                continue;
            }
            if (current == '"' || current == '\'') { quote = current; continue; }
            if (current == '[') { squareDepth++; continue; }
            if (current == ']') { if (squareDepth > 0) squareDepth--; continue; }
            if (current == '(') { parenthesisDepth++; continue; }
            if (current == ')') { if (parenthesisDepth > 0) parenthesisDepth--; continue; }
            if (current == '\\') {
                // The space that ends a hexadecimal escape and an escaped combinator belong to the name.
                index += HtmlCssEscapeDecoder.TryDecodeEscape(selector, index, out _, out int consumed) ? consumed - 1 : 1;
                continue;
            }
            if (squareDepth == 0 && parenthesisDepth == 0
                && (char.IsWhiteSpace(current) || current == '>' || current == '+' || current == '~')) {
                start = index + 1;
            }
        }
        return start;
    }

    private static string FindTopLevelSimpleToken(string compound, char marker) {
        int squareDepth = 0;
        int parenthesisDepth = 0;
        char quote = '\0';
        for (int index = 0; index < compound.Length; index++) {
            char current = compound[index];
            if (quote != '\0') {
                if (current == quote && !IsEscaped(compound, index)) quote = '\0';
                continue;
            }
            if (current == '"' || current == '\'') { quote = current; continue; }
            if (current == '[') { squareDepth++; continue; }
            if (current == ']') { if (squareDepth > 0) squareDepth--; continue; }
            if (current == '(') { parenthesisDepth++; continue; }
            if (current == ')') { if (parenthesisDepth > 0) parenthesisDepth--; continue; }
            if (squareDepth != 0 || parenthesisDepth != 0 || current != marker || IsEscaped(compound, index)) continue;
            int tokenStart = index + 1;
            int tokenLength = ReadSimpleIdentifier(compound, tokenStart);
            int tokenEnd = tokenStart + tokenLength;
            if (tokenLength > 0 && IsCandidateTokenBoundary(compound, tokenEnd)) {
                return compound.Substring(tokenStart, tokenLength);
            }
            if (tokenLength > 0) index = tokenEnd - 1;
        }
        return string.Empty;
    }

    private static bool IsCandidateTokenBoundary(string compound, int index) =>
        index >= compound.Length
        || compound[index] == '#'
        || compound[index] == '.'
        || compound[index] == '['
        || compound[index] == ':';

    private static int ReadSimpleIdentifier(string value, int start) {
        int index = start;
        while (index < value.Length && IsIdentifierCharacter(value[index])) index++;
        return index - start;
    }

    private static bool MatchesSelector(IElement element, string selector) {
        try {
            return element.Matches(selector);
        } catch (DomException) {
            return MatchesSimpleSelector(element, selector);
        }
    }

    internal static bool MatchProviderSelector(IElement element, string selector, HtmlCssProcessingBudget budget) {
        budget.RecordProviderMatch(element, selector);
        return MatchesSelector(element, selector);
    }

    private static bool MatchesSelector(IElement element, StyleRule rule, HtmlCssProcessingBudget budget) {
        // Owned matching counts each compound and DOM traversal itself.
        if (rule.OwnedSelector != null) {
            return rule.MatchesComposedTree
                ? rule.OwnedSelector.Matches(budget.SelectorElements.Get(element), budget.SelectorMatchContext)
                : rule.OwnedSelector.Matches(budget.TreeSelectorElements.Get(element), budget.TreeSelectorMatchContext);
        }
        string selector = TryParsePseudoElementSelector(rule.Selector, out string host, out _) ? host : rule.Selector;
        if (rule.ProviderSelector == null) return MatchProviderSelector(element, selector, budget);
        budget.RecordProviderMatch(element, selector);
        return rule.ProviderSelector.Match(element, element);
    }

    /// <summary>
    /// Parser bounds for the selectors of a document, a little wider than those of a standalone selector. Matching
    /// recurses once for each compound, so their total also bounds the stack that matching needs.
    /// </summary>
    internal static OfficeIMO.Html.Css.HtmlCssSelectorOptions CreateSelectorOptions(OfficeIMO.Html.Css.HtmlCssNamespaceContext? namespaces = null) =>
        new OfficeIMO.Html.Css.HtmlCssSelectorOptions {
            MaxCompounds = 512,
            MaxSimpleSelectors = 1024,
            MaxSelectors = 1024,
            MaxNestingDepth = 32,
            Namespaces = namespaces
        };


    private static bool MatchesSimpleSelector(IElement element, string selector) {
        if (selector.StartsWith(".", StringComparison.Ordinal)) {
            return MatchesClass(element, selector.Substring(1));
        }

        if (selector.StartsWith("#", StringComparison.Ordinal)) {
            return UsesQuirksIdClassMatching(element.Owner)
                ? OfficeIMO.Html.Css.HtmlCssAscii.EqualsIgnoreCase(element.Id ?? string.Empty, selector.Substring(1))
                : string.Equals(element.Id, selector.Substring(1), StringComparison.Ordinal);
        }

        return string.Equals(element.TagName, selector, StringComparison.OrdinalIgnoreCase);
    }

    private static bool UsesQuirksIdClassMatching(IDocument? document) => document?.CompatMode == "BackCompat";

    private static string SelectorIdentityKey(string value, bool quirksMode) =>
        quirksMode ? OfficeIMO.Html.Css.HtmlCssAscii.ToLowerInvariant(value) : value;

    // Reading the class list of an element builds one that stays with the element, so elements without a class are left alone.
    private static IEnumerable<string> GetClasses(IElement element) =>
        string.IsNullOrEmpty(element.ClassName) ? Array.Empty<string>() : element.ClassList;

    private static bool MatchesClass(IElement element, string name) {
        if (!UsesQuirksIdClassMatching(element.Owner)) return !string.IsNullOrEmpty(element.ClassName) && element.ClassList.Contains(name);
        foreach (string token in GetClasses(element))
            if (OfficeIMO.Html.Css.HtmlCssAscii.EqualsIgnoreCase(token, name)) return true;
        return false;
    }

    internal static bool TryParsePseudoElementSelector(string selector, out string hostSelector, out HtmlPseudoElementKind kind) {
        string value = selector.TrimEnd();
        if (TryTrimPseudoElement(value, "::before", out hostSelector)
            || TryTrimPseudoElement(value, ":before", out hostSelector)) {
            kind = HtmlPseudoElementKind.Before;
            return true;
        }

        if (TryTrimPseudoElement(value, "::after", out hostSelector)
            || TryTrimPseudoElement(value, ":after", out hostSelector)) {
            kind = HtmlPseudoElementKind.After;
            return true;
        }

        if (TryTrimPseudoElement(value, "::marker", out hostSelector)) {
            kind = HtmlPseudoElementKind.Marker;
            return true;
        }

        if (TryTrimPseudoElement(value, "::footnote-call", out hostSelector)) {
            kind = HtmlPseudoElementKind.FootnoteCall;
            return true;
        }

        if (TryTrimPseudoElement(value, "::footnote-marker", out hostSelector)) {
            kind = HtmlPseudoElementKind.FootnoteMarker;
            return true;
        }

        if (TryTrimPseudoElement(value, "::first-letter", out hostSelector)
            || TryTrimPseudoElement(value, ":first-letter", out hostSelector)) {
            kind = HtmlPseudoElementKind.FirstLetter;
            return true;
        }

        if (TryTrimPseudoElement(value, "::first-line", out hostSelector)
            || TryTrimPseudoElement(value, ":first-line", out hostSelector)) {
            kind = HtmlPseudoElementKind.FirstLine;
            return true;
        }

        if (TryTrimPseudoElement(value, "::placeholder", out hostSelector)
            || TryTrimPseudoElement(value, "::-webkit-input-placeholder", out hostSelector)) {
            kind = HtmlPseudoElementKind.Placeholder;
            return true;
        }

        hostSelector = string.Empty;
        kind = HtmlPseudoElementKind.Before;
        return false;
    }

    private static bool TryTrimPseudoElement(string selector, string suffix, out string hostSelector) {
        if (!selector.EndsWith(suffix, StringComparison.OrdinalIgnoreCase)) {
            hostSelector = string.Empty;
            return false;
        }

        hostSelector = selector.Substring(0, selector.Length - suffix.Length).TrimEnd();
        if (hostSelector.Length == 0) hostSelector = "*";
        return true;
    }


    private static Specificity CalculateSpecificity(string selector) {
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
                i = SkipIdentifier(selector, i + 1);
            } else if (current == '.') {
                classesAttributesAndPseudoClasses++;
                i = SkipIdentifier(selector, i + 1);
            } else if (current == ':') {
                if (i + 1 < selector.Length && selector[i + 1] == ':') {
                    elements++;
                    i = SkipIdentifier(selector, i + 2);
                } else {
                    int nameStart = i + 1;
                    int nameEnd = SkipIdentifier(selector, nameStart);
                    string pseudoName = selector.Substring(nameStart, nameEnd - nameStart + 1);
                    if (nameEnd + 1 < selector.Length && selector[nameEnd + 1] == '(') {
                        int close = FindMatchingParenthesis(selector, nameEnd + 1);
                        if (close > nameEnd + 1) {
                            string argument = selector.Substring(nameEnd + 2, close - nameEnd - 2);
                            if (string.Equals(pseudoName, "where", StringComparison.OrdinalIgnoreCase)) {
                                i = close;
                                continue;
                            }

                            if (string.Equals(pseudoName, "is", StringComparison.OrdinalIgnoreCase)
                                || string.Equals(pseudoName, "not", StringComparison.OrdinalIgnoreCase)
                                || string.Equals(pseudoName, "has", StringComparison.OrdinalIgnoreCase)) {
                                Specificity argumentSpecificity = MaxSpecificity(argument);
                                ids += argumentSpecificity.Ids;
                                classesAttributesAndPseudoClasses += argumentSpecificity.ClassesAttributesAndPseudoClasses;
                                elements += argumentSpecificity.Elements;
                                i = close;
                                continue;
                            }

                            classesAttributesAndPseudoClasses++;
                            i = close;
                            continue;
                        }
                    }

                    if (string.Equals(pseudoName, "before", StringComparison.OrdinalIgnoreCase)
                        || string.Equals(pseudoName, "after", StringComparison.OrdinalIgnoreCase)
                        || string.Equals(pseudoName, "marker", StringComparison.OrdinalIgnoreCase)) {
                        elements++;
                        i = nameEnd;
                        continue;
                    }

                    classesAttributesAndPseudoClasses++;
                    i = nameEnd;
                }
            } else if (IsElementStart(selector, i)) {
                elements++;
                i = SkipIdentifier(selector, i);
            }
        }

        return new Specificity(ids, classesAttributesAndPseudoClasses, elements);
    }

    private static Specificity MaxSpecificity(string selectorList) {
        var max = new Specificity(0, 0, 0);
        foreach (string selector in SplitSelectorList(selectorList)) {
            Specificity specificity = CalculateSpecificity(selector);
            if (specificity.CompareTo(max) > 0) {
                max = specificity;
            }
        }

        return max;
    }

    private static int FindMatchingParenthesis(string text, int openIndex) {
        int depth = 0;
        char quote = '\0';
        for (int i = openIndex; i < text.Length; i++) {
            char current = text[i];
            if (quote != '\0') {
                if (current == quote && !IsEscaped(text, i)) {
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
            } else if (current == ')') {
                depth--;
                if (depth == 0) {
                    return i;
                }
            }
        }

        return -1;
    }

    private static int SkipIdentifier(string selector, int index) {
        int current = index;
        while (current < selector.Length && IsIdentifierCharacter(selector[current])) {
            current++;
        }

        return current - 1;
    }

    private static bool IsElementStart(string selector, int index) {
        char current = selector[index];
        if (!char.IsLetter(current)) {
            return false;
        }

        if (index > 0) {
            char previous = selector[index - 1];
            if (previous == '#' || previous == '.' || previous == '-' || previous == '_' || previous == ':') {
                return false;
            }
        }

        return true;
    }

    private static bool IsIdentifierCharacter(char value) {
        return char.IsLetterOrDigit(value) || value == '-' || value == '_';
    }

}
