using AngleSharp.Dom;
using AngleSharp.Html.Dom;
using OfficeIMO.Html.Css;

namespace OfficeIMO.Html;

public static partial class HtmlResourcePipeline {
    /// <summary>
    /// Matches the selectors of one document during resource discovery. It remembers what it found and counts the rest
    /// against <see cref="HtmlConversionLimits.MaxSelectorEvaluations"/>.
    /// </summary>
    private sealed class CssSelectorMatcher {
        private const int MaximumRetainedElements = 1_048_576;
        private readonly HtmlCssProcessingBudget _budget;
        private readonly CancellationToken _cancellationToken;
        private readonly HtmlComputedStyleEngine.SelectorCandidateIndex _candidates;
        private readonly Dictionary<string, ParsedSelector> _selectors = new(StringComparer.Ordinal);
        private readonly Dictionary<string, IReadOnlyList<IElement>> _selected = new(StringComparer.Ordinal);
        private readonly Dictionary<string, bool> _present = new(StringComparer.Ordinal);
        private readonly Dictionary<(string Selector, IElement Element), int> _distances = new();
        private readonly Dictionary<IElement, CssCustomPropertyScope> _scopes = new();
        private readonly Dictionary<string, CssSelectorParts> _parts = new(StringComparer.Ordinal);
        private string? _lastPartsSelector;
        private CssSelectorParts? _lastParts;
        private int _selectedElements;

        internal CssSelectorMatcher(IHtmlDocument document, HtmlCssProcessingBudget budget, CancellationToken cancellationToken) {
            _cancellationToken = cancellationToken;
            _budget = budget;
            _candidates = new HtmlComputedStyleEngine.SelectorCandidateIndex(document);
        }

        /// <summary>What a style rule's selector list selects, kept for the declarations of the same rule.</summary>
        internal Dictionary<string, IReadOnlyList<IElement>> SelectorLists { get; } = new(StringComparer.Ordinal);

        internal Dictionary<string, bool> ActiveSelectorLists { get; } = new(StringComparer.Ordinal);

        internal Dictionary<string, bool> UsedKeyframes { get; } = new(StringComparer.Ordinal);

        /// <summary>Counts work that follows from matching, such as comparing the declarations of a property.</summary>
        internal void RecordWork(int amount = 1) {
            _cancellationToken.ThrowIfCancellationRequested();
            _budget.RecordSelectorEvaluations(amount);
        }

        internal bool IsValid(string selector) => Parse(selector).IsValid;

        internal bool Matches(IElement element, string selector) => Matches(element, selector, Parse(selector));

        internal bool IsPresent(string selector) {
            if (_present.TryGetValue(selector, out bool present)) return present;
            ParsedSelector parsed = Parse(selector);
            if (parsed.IsValid) {
                foreach (IElement element in _candidates.GetCandidates(selector)) {
                    if (!Matches(element, selector, parsed)) continue;
                    present = true;
                    break;
                }
            }
            _present[selector] = present;
            return present;
        }

        internal IReadOnlyList<IElement> Select(string selector) {
            if (_selected.TryGetValue(selector, out IReadOnlyList<IElement>? selected)) return selected;
            ParsedSelector parsed = Parse(selector);
            var matches = new List<IElement>();
            if (parsed.IsValid) {
                foreach (IElement element in _candidates.GetCandidates(selector)) {
                    if (Matches(element, selector, parsed)) matches.Add(element);
                }
            }
            ReserveElements(matches.Count);
            _selected[selector] = matches;
            return matches;
        }

        /// <summary>Counts elements about to be kept, and empties the caches when they are full.</summary>
        internal void ReserveElements(int elements) {
            _selectedElements += elements + 1;
            if (_selectedElements <= MaximumRetainedElements) return;
            _selectedElements = elements + 1;
            _selected.Clear();
            SelectorLists.Clear();
        }

        /// <summary>How many levels above the element the nearest match is, or <see cref="int.MaxValue"/> when there is none.</summary>
        internal int GetDistance(IElement element, string selector) {
            int levels = 0;
            int distance = int.MaxValue;
            for (IElement? current = element; current != null; current = current.ParentElement, levels++) {
                if (_distances.TryGetValue((selector, current), out int known)) {
                    distance = known == int.MaxValue ? known : known + levels;
                    break;
                }
                if (ElementMatchesSelector(current, selector, this)) {
                    distance = levels;
                    break;
                }
            }

            if (_distances.Count >= MaximumRetainedElements) _distances.Clear();
            IElement? passed = element;
            for (int level = 0; level <= levels && passed != null; level++, passed = passed.ParentElement) {
                _distances[(selector, passed)] = distance == int.MaxValue ? distance : distance - level;
            }
            return distance;
        }

        /// <summary>
        /// The custom properties an element sees: those of the document, then those of the style attributes around it. Each
        /// style attribute is read once, and the elements below it share what it declares.
        /// </summary>
        internal CssCustomPropertyScope GetScope(
            IElement? element,
            CssCustomPropertyScope documentScope,
            IReadOnlyDictionary<IElement, int> inlineSourceOrders,
            HtmlResourcePipelineOptions options) {
            var styled = new Stack<IElement>();
            CssCustomPropertyScope scope = documentScope;
            for (IElement? current = element; current != null; current = current.ParentElement) {
                if (_scopes.TryGetValue(current, out CssCustomPropertyScope? known)) {
                    scope = known;
                    break;
                }
                if (inlineSourceOrders.ContainsKey(current) && !string.IsNullOrEmpty(current.GetAttribute("style"))) styled.Push(current);
            }

            while (styled.Count != 0) {
                IElement owner = styled.Pop();
                string css = MaskCssComments(owner.GetAttribute("style")!);
                Dictionary<string, List<CssCustomPropertyDefinition>> definitions = ExtractCustomPropertyDefinitions(
                    css, GetInactiveCssRuleRanges(css, options), inlineSourceOrders[owner], isInline: true, sourceOwner: owner);
                if (definitions.Count != 0) scope = new CssCustomPropertyScope(scope, definitions);
                _scopes.Add(owner, scope);
            }
            return scope;
        }

        /// <summary>The trimmed members of a selector list.</summary>
        internal CssSelectorParts GetParts(string selector) {
            if (ReferenceEquals(selector, _lastPartsSelector)) return _lastParts!;
            if (!_parts.TryGetValue(selector, out CssSelectorParts? parts)) {
                parts = new CssSelectorParts(SplitTopLevelList(selector).Select(part => part.Trim()).ToArray());
                _parts.Add(selector, parts);
            }
            _lastPartsSelector = selector;
            _lastParts = parts;
            return parts;
        }

        private bool Matches(IElement element, string selector, ParsedSelector parsed) =>
            parsed.IsValid && (parsed.Selector != null
                ? parsed.Selector.Matches(_budget.SelectorElements.Get(element), _budget.SelectorMatchContext)
                : HtmlComputedStyleEngine.MatchProviderSelector(element, selector, _budget));

        private ParsedSelector Parse(string selector) {
            if (_selectors.TryGetValue(selector, out ParsedSelector parsed)) return parsed;
            HtmlCssSelector? owned = null;
            try {
                owned = HtmlCssSelectorParser.ParseHybrid(selector, HtmlComputedStyleEngine.CreateSelectorOptions(), _cancellationToken,
                    retainPseudoElements: true).Selector;
            } catch (HtmlLimitExceededException exception) when (exception.Owner == HtmlLimitOwners.CssSelector) {
                // The provider matches a selector this long, with its worst case counted first.
            }
            bool isValid = owned is { RequiresProviderMatching: false } || HtmlCssProviderParsers.CanParseSelector(selector);
            parsed = new ParsedSelector(owned, isValid);
            _selectors.Add(selector, parsed);
            return parsed;
        }

        private readonly struct ParsedSelector {
            internal ParsedSelector(HtmlCssSelector? selector, bool isValid) {
                Selector = selector;
                IsValid = isValid;
            }

            internal HtmlCssSelector? Selector { get; }
            internal bool IsValid { get; }
        }
    }

    /// <summary>The members of a selector list.</summary>
    private sealed class CssSelectorParts {
        private HashSet<string>? _names;

        internal CssSelectorParts(string[] parts) => Parts = parts;

        internal IReadOnlyList<string> Parts { get; }

        internal bool Contains(string selector) =>
            (_names ??= new HashSet<string>(Parts, StringComparer.OrdinalIgnoreCase)).Contains(selector);
    }

    /// <summary>Custom property definitions, with those of an outer scope first.</summary>
    private sealed class CssCustomPropertyScope {
        private readonly CssCustomPropertyScope? _outer;
        private readonly IReadOnlyDictionary<string, List<CssCustomPropertyDefinition>> _definitions;

        internal CssCustomPropertyScope(CssCustomPropertyScope? outer, IReadOnlyDictionary<string, List<CssCustomPropertyDefinition>> definitions) {
            _outer = outer;
            _definitions = definitions;
            IsEmpty = definitions.Count == 0 && (outer == null || outer.IsEmpty);
        }

        internal bool IsEmpty { get; }

        /// <summary>Whether a property resolves where a selector uses it, kept because one rule can use it many times.</summary>
        internal Dictionary<(string Name, string UseSelector), bool> Resolved { get; } = new();

        internal bool Contains(string name) {
            for (CssCustomPropertyScope? scope = this; scope != null; scope = scope._outer) {
                if (scope._definitions.ContainsKey(name)) return true;
            }
            return false;
        }

        internal IReadOnlyList<CssCustomPropertyDefinition> Get(string name) {
            var found = new Stack<List<CssCustomPropertyDefinition>>();
            for (CssCustomPropertyScope? scope = this; scope != null; scope = scope._outer) {
                if (scope._definitions.TryGetValue(name, out List<CssCustomPropertyDefinition>? definitions)) found.Push(definitions);
            }
            if (found.Count == 0) return Array.Empty<CssCustomPropertyDefinition>();
            return found.Count == 1 ? found.Pop() : found.SelectMany(definitions => definitions).ToArray();
        }
    }
}
