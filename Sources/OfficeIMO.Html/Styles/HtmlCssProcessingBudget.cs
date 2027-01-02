namespace OfficeIMO.Html;

/// <summary>Tracks operation-wide CSS parsing and selector-matching complexity.</summary>
internal sealed class HtmlCssProcessingBudget {
    private const int DefaultNestingDepth = 256;
    private readonly HtmlConversionLimits _limits;
    private readonly bool _hasConfiguredLimits;
    private readonly System.Func<string, bool>? _selectorPresence;
    private readonly CancellationToken _cancellationToken;
    private Dictionary<string, ProviderSelectorShape>? _providerSelectors;
    private long _declarations;
    private long _rules;
    private long _ruleCandidates;
    private long _selectorEvaluations;

    internal HtmlCssProcessingBudget(HtmlConversionLimits? limits,
        System.Func<string, bool>? selectorPresence = null,
        CancellationToken cancellationToken = default) {
        _hasConfiguredLimits = limits != null;
        _limits = (limits ?? new HtmlConversionLimits()).Clone();
        _selectorPresence = selectorPresence;
        TreeSelectorElements = SelectorElements;
        _cancellationToken = cancellationToken;
        SelectorMatchContext = TreeSelectorMatchContext = CreateSelectorMatchContext();
    }

    internal OfficeIMO.Html.Css.HtmlCssSelectorMatchContext SelectorMatchContext { get; private set; }

    internal HtmlComputedStyleEngine.AngleSharpSelectorElementCache SelectorElements { get; private set; } = new();

    /// <summary>Elements whose ancestors stay inside their shadow tree; the same as <see cref="SelectorElements"/> without shadow trees.</summary>
    internal HtmlComputedStyleEngine.AngleSharpSelectorElementCache TreeSelectorElements { get; private set; }

    /// <summary>Match state for <see cref="TreeSelectorElements"/>. It retains elements, so the two views cannot share one.</summary>
    internal OfficeIMO.Html.Css.HtmlCssSelectorMatchContext TreeSelectorMatchContext { get; private set; }

    internal void SeparateShadowTrees() {
        TreeSelectorElements = new HtmlComputedStyleEngine.AngleSharpSelectorElementCache { FollowsShadowTrees = true };
        TreeSelectorMatchContext = CreateSelectorMatchContext();
    }

    private OfficeIMO.Html.Css.HtmlCssSelectorMatchContext CreateSelectorMatchContext() => new(RecordSelectorEvaluation, _cancellationToken,
        (element, selector) => element.Identity is AngleSharp.Dom.IElement providerElement
            && HtmlComputedStyleEngine.MatchProviderSelector(providerElement, selector, this));

    /// <summary>
    /// Drops the elements seen while selectors were matched. The styles of a document keep their budget, and layout needs
    /// only its counters and limits.
    /// </summary>
    internal void ReleaseSelectorElements() {
        SelectorElements = TreeSelectorElements = new HtmlComputedStyleEngine.AngleSharpSelectorElementCache();
        SelectorMatchContext = TreeSelectorMatchContext = CreateSelectorMatchContext();
    }

    internal HtmlComputedStyleEngine.ProviderDeclarationQueryCache ProviderDeclarationQueries { get; } = new();

    internal OfficeIMO.Html.Css.HtmlCssSyntaxOptions CreateInlineSyntaxOptions() =>
        new OfficeIMO.Html.Css.HtmlCssSyntaxOptions {
            MaxInputCharacters = null,
            MaxTokens = _hasConfiguredLimits ? _limits.MaxCssTokens : null,
            // The parser descends nested blocks and functions recursively, so it always gets a depth.
            MaxNestingDepth = _limits.MaxCssNestingDepth ?? DefaultNestingDepth,
            MaxSyntaxNodes = _hasConfiguredLimits ? _limits.MaxCssSyntaxNodes : null
        };

    internal OfficeIMO.Html.Css.HtmlCssSyntaxOptions CreateStylesheetSyntaxOptions() => CreateInlineSyntaxOptions();

    internal void RecordDeclarations(int declarationCount) {
        _declarations += declarationCount;
        if (_limits.MaxCssDeclarations.HasValue && _declarations > _limits.MaxCssDeclarations.Value) {
            throw Limit(
                HtmlConversionDiagnosticCodes.CssDeclarationLimitExceeded,
                nameof(HtmlConversionLimits.MaxCssDeclarations),
                _declarations,
                _limits.MaxCssDeclarations.Value);
        }
    }

    internal bool HasDeclarationLimit => _limits.MaxCssDeclarations.HasValue;

    internal bool CanRetainSelector(string selector) => _selectorPresence?.Invoke(selector) ?? true;

    internal void RecordRuleCandidate() {
        _ruleCandidates++;
        if (_limits.MaxCssRuleCandidates.HasValue && _ruleCandidates > _limits.MaxCssRuleCandidates.Value) {
            throw Limit(
                HtmlConversionDiagnosticCodes.CssRuleLimitExceeded,
                nameof(HtmlConversionLimits.MaxCssRuleCandidates),
                _ruleCandidates,
                _limits.MaxCssRuleCandidates.Value);
        }
    }

    internal void RecordRule(int declarationCount) {
        _rules++;
        if (_limits.MaxCssRules.HasValue && _rules > _limits.MaxCssRules.Value) {
            throw Limit(
                HtmlConversionDiagnosticCodes.CssRuleLimitExceeded,
                nameof(HtmlConversionLimits.MaxCssRules),
                _rules,
                _limits.MaxCssRules.Value);
        }

        RecordDeclarations(declarationCount);
    }

    internal void RecordDeclaration() => RecordDeclarations(1);

    internal void RecordSelectorEvaluation() => RecordSelectorEvaluations(1);

    /// <summary>
    /// Counts a match that the provider makes on its own. It tries every combination of ancestors and siblings that the
    /// combinators allow and cannot be interrupted, so the combinations are counted before it starts.
    /// </summary>
    internal void RecordProviderMatch(AngleSharp.Dom.IElement element, string selector) {
        _cancellationToken.ThrowIfCancellationRequested();
        _providerSelectors ??= new Dictionary<string, ProviderSelectorShape>(StringComparer.Ordinal);
        if (!_providerSelectors.TryGetValue(selector, out ProviderSelectorShape shape)) {
            shape = ProviderSelectorShape.Read(selector);
            HtmlCssProviderParsers.ThrowIfDeeperThanSupported(shape.Depth);
            _providerSelectors.Add(selector, shape);
        }
        RecordSelectorEvaluations(shape.CountCombinations(element));
    }

    internal void RecordSelectorEvaluations(long count) {
        _selectorEvaluations = count > long.MaxValue - _selectorEvaluations ? long.MaxValue : _selectorEvaluations + count;
        if (_limits.MaxSelectorEvaluations.HasValue && _selectorEvaluations > _limits.MaxSelectorEvaluations.Value) {
            throw Limit(
                HtmlConversionDiagnosticCodes.CssSelectorEvaluationLimitExceeded,
                nameof(HtmlConversionLimits.MaxSelectorEvaluations),
                _selectorEvaluations,
                _limits.MaxSelectorEvaluations.Value);
        }
    }

    internal void ValidateRegistrationFanout(int registrations, long elements) {
        if (!_limits.MaxCssDeclarations.HasValue) return;
        long applications = (long)registrations * elements;
        if (applications > _limits.MaxCssDeclarations.Value) {
            throw Limit(
                HtmlConversionDiagnosticCodes.CssDeclarationLimitExceeded,
                nameof(HtmlConversionLimits.MaxCssDeclarations),
                applications,
                _limits.MaxCssDeclarations.Value);
        }
    }

    internal void RecordNestingDepth(int depth) {
        int maximum = _limits.MaxCssNestingDepth ?? 256;
        if (depth > maximum) {
            throw Limit(
                HtmlConversionDiagnosticCodes.CssNestingDepthLimitExceeded,
                nameof(HtmlConversionLimits.MaxCssNestingDepth),
                depth,
                maximum);
        }
    }

    internal void ValidateResolvedSelectorList(int selectors, long characters) {
        if (_limits.MaxCssSelectorsPerRule.HasValue && selectors > _limits.MaxCssSelectorsPerRule.Value) {
            throw Limit(
                HtmlConversionDiagnosticCodes.CssSelectorExpansionLimitExceeded,
                nameof(HtmlConversionLimits.MaxCssSelectorsPerRule),
                selectors,
                _limits.MaxCssSelectorsPerRule.Value);
        }
        if (_limits.MaxCssSelectorCharacters.HasValue && characters > _limits.MaxCssSelectorCharacters.Value) {
            throw Limit(
                HtmlConversionDiagnosticCodes.CssSelectorExpansionLimitExceeded,
                nameof(HtmlConversionLimits.MaxCssSelectorCharacters),
                characters,
                _limits.MaxCssSelectorCharacters.Value);
        }
    }

    internal OfficeLimitExceededException TranslateSyntaxLimit(HtmlLimitExceededException exception) {
        string code;
        string source;
        switch (exception.LimitName) {
            case nameof(OfficeIMO.Html.Css.HtmlCssSyntaxOptions.MaxTokens):
                code = HtmlConversionDiagnosticCodes.CssTokenLimitExceeded;
                source = nameof(HtmlConversionLimits.MaxCssTokens);
                break;
            case nameof(OfficeIMO.Html.Css.HtmlCssSyntaxOptions.MaxSyntaxNodes):
                code = HtmlConversionDiagnosticCodes.CssSyntaxNodeLimitExceeded;
                source = nameof(HtmlConversionLimits.MaxCssSyntaxNodes);
                break;
            default:
                code = HtmlConversionDiagnosticCodes.CssNestingDepthLimitExceeded;
                source = nameof(HtmlConversionLimits.MaxCssNestingDepth);
                break;
        }

        return HtmlDomLimit.Exceeded(
            code,
            "CSS processing exceeded the configured conversion complexity limit.",
            source,
            exception.Actual,
            exception.Limit,
            exception);
    }

    private readonly struct ProviderSelectorShape {
        private readonly int _ranging;
        private readonly bool _reachesSiblings;
        private readonly bool _reachesDescendants;
        private readonly int _baseCost;

        private ProviderSelectorShape(int ranging, bool reachesSiblings, bool reachesDescendants, int baseCost, int depth) {
            _ranging = ranging;
            _reachesSiblings = reachesSiblings;
            _reachesDescendants = reachesDescendants;
            _baseCost = baseCost;
            Depth = depth;
        }

        /// <summary>How deep the provider recurses: once for each combinator on the way to the innermost selector, and once for each function.</summary>
        internal int Depth { get; }

        internal static ProviderSelectorShape Read(string selector) {
            // A selector the provider cannot read matches nothing and costs nothing to match.
            if (!HtmlCssProviderParsers.CanParseSelector(selector)) return new ProviderSelectorShape(0, false, false, 1, 0);
            int ranging = 0;
            bool siblings = false, descendants = false, spaced = false;
            char previous = ',';
            var outer = new Stack<(int Combinators, int Inner, int Deepest)>();
            int combinators = 0, inner = 0, deepest = 0;
            for (int index = 0; index < selector.Length; index++) {
                char current = selector[index];
                if (char.IsWhiteSpace(current)) { spaced = true; continue; }
                if (current == '|' && index + 1 < selector.Length && selector[index + 1] == '|') {
                    // The column combinator reaches cells outside the ancestors and siblings of an element.
                    ranging++;
                    combinators++;
                    descendants = true;
                    spaced = false;
                    previous = '>';
                    index++;
                    continue;
                }
                bool isCombinator = current is '>' or '+' or '~' or ',' or ')';
                if (spaced && !isCombinator && previous is not ('>' or '+' or '~' or ',' or '(')) { ranging++; combinators++; }
                if (current is '>' or '+' or '~') combinators++;
                if (current == '~') { ranging++; siblings = true; }
                spaced = false;
                previous = current;
                if (current == '\\') index += HtmlCssEscapeDecoder.TryDecodeEscape(selector, index, out _, out int consumed) ? consumed - 1 : 1;
                else if (current is '[' or '"' or '\'') index = FindEnd(selector, index);
                else if (current == ',') {
                    deepest = Math.Max(deepest, combinators + inner);
                    combinators = inner = 0;
                } else if (current == '(') {
                    outer.Push((combinators, inner, deepest));
                    combinators = inner = deepest = 0;
                } else if (current == ')' && outer.Count != 0) {
                    int nested = 1 + Math.Max(deepest, combinators + inner);
                    (combinators, inner, deepest) = outer.Pop();
                    inner = Math.Max(inner, nested);
                } else if (current == ':' && string.Compare(selector, index, ":has(", 0, 5, StringComparison.OrdinalIgnoreCase) == 0) {
                    ranging++;
                    descendants = true;
                }
            }
            return new ProviderSelectorShape(ranging, siblings, descendants, 1 + selector.Length / 64, Math.Max(deepest, combinators + inner));
        }

        private static int FindEnd(string selector, int start) {
            char close = selector[start] == '[' ? ']' : selector[start];
            for (int index = start + 1; index < selector.Length; index++) {
                char current = selector[index];
                if (current == '\\') index++;
                else if (current == close) return index;
                else if (close == ']' && current is '"' or '\'') index = FindEnd(selector, index);
            }
            return selector.Length;
        }

        internal long CountCombinations(AngleSharp.Dom.IElement element) {
            if (_ranging == 0) return _baseCost;
            long reach = 0;
            if (_reachesDescendants) reach = element.Owner?.All.Length ?? 0;
            for (AngleSharp.Dom.IElement? ancestor = element; ancestor != null; ancestor = ancestor.ParentElement) {
                reach++;
                if (!_reachesSiblings) continue;
                for (AngleSharp.Dom.IElement? sibling = ancestor.PreviousElementSibling; sibling != null; sibling = sibling.PreviousElementSibling) reach++;
            }
            // Each combinator moves on from where the previous one ended, so the order of the elements is fixed.
            double combinations = 1;
            for (int index = 0; index < _ranging && combinations < long.MaxValue / 1024D; index++) {
                combinations = _reachesDescendants ? combinations * reach : Math.Max(reach, combinations * Math.Max(1, reach - index) / (index + 1));
            }
            return combinations >= long.MaxValue / 1024D ? long.MaxValue / 1024 : _baseCost * (long)combinations;
        }
    }

    private static OfficeLimitExceededException Limit(string code, string source, long actual, long limit) =>
        HtmlDomLimit.Exceeded(code, "CSS processing exceeded the configured conversion complexity limit.", source, actual, limit);
}
