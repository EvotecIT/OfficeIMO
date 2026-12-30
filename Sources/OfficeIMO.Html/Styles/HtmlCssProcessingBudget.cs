namespace OfficeIMO.Html;

/// <summary>Tracks operation-wide CSS parsing and selector-matching complexity.</summary>
internal sealed class HtmlCssProcessingBudget {
    private const int DefaultNestingDepth = 256;
    private readonly HtmlConversionLimits _limits;
    private readonly bool _hasConfiguredLimits;
    private readonly System.Func<string, bool>? _selectorPresence;
    private readonly System.Func<OfficeIMO.Html.Css.IHtmlCssSelectorElement, string, bool>? _providerMatcher;
    private long _declarations;
    private long _rules;
    private long _ruleCandidates;
    private long _selectorEvaluations;

    internal HtmlCssProcessingBudget(HtmlConversionLimits? limits,
        System.Func<OfficeIMO.Html.Css.IHtmlCssSelectorElement, string, bool>? providerMatcher = null,
        System.Func<string, bool>? selectorPresence = null) {
        _hasConfiguredLimits = limits != null;
        _limits = (limits ?? new HtmlConversionLimits()).Clone();
        _selectorPresence = selectorPresence;
        TreeSelectorElements = SelectorElements;
        _providerMatcher = providerMatcher;
        SelectorMatchContext = TreeSelectorMatchContext = new OfficeIMO.Html.Css.HtmlCssSelectorMatchContext(
            RecordSelectorEvaluation, default, providerMatcher);
    }

    internal OfficeIMO.Html.Css.HtmlCssSelectorMatchContext SelectorMatchContext { get; private set; }

    internal HtmlComputedStyleEngine.AngleSharpSelectorElementCache SelectorElements { get; private set; } = new();

    /// <summary>Elements whose ancestors stay inside their shadow tree; the same as <see cref="SelectorElements"/> without shadow trees.</summary>
    internal HtmlComputedStyleEngine.AngleSharpSelectorElementCache TreeSelectorElements { get; private set; }

    /// <summary>Match state for <see cref="TreeSelectorElements"/>. It retains elements, so the two views cannot share one.</summary>
    internal OfficeIMO.Html.Css.HtmlCssSelectorMatchContext TreeSelectorMatchContext { get; private set; }

    internal void SeparateShadowTrees() {
        TreeSelectorElements = new HtmlComputedStyleEngine.AngleSharpSelectorElementCache { FollowsShadowTrees = true };
        TreeSelectorMatchContext = new OfficeIMO.Html.Css.HtmlCssSelectorMatchContext(RecordSelectorEvaluation, default, _providerMatcher);
    }

    /// <summary>
    /// Drops the elements seen while selectors were matched. The styles of a document keep their budget, and layout needs
    /// only its counters and limits.
    /// </summary>
    internal void ReleaseSelectorElements() {
        SelectorElements = TreeSelectorElements = new HtmlComputedStyleEngine.AngleSharpSelectorElementCache();
        SelectorMatchContext = TreeSelectorMatchContext = new OfficeIMO.Html.Css.HtmlCssSelectorMatchContext(
            RecordSelectorEvaluation, default, _providerMatcher);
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

    internal void RecordSelectorEvaluation() {
        _selectorEvaluations++;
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

    private static OfficeLimitExceededException Limit(string code, string source, long actual, long limit) =>
        HtmlDomLimit.Exceeded(code, "CSS processing exceeded the configured conversion complexity limit.", source, actual, limit);
}
