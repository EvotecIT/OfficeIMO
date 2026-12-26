namespace OfficeIMO.Html;

public static partial class HtmlComputedStyleEngine {
    private const int MaximumIgnoredDeclarations = 64;
    private const int MaximumIgnoredValueLength = 256;

    // Properties without an effect on a static page: interaction, scrolling, motion, speech and engine hints.
    private static readonly HashSet<string> StaticallyInertProperties = new(StringComparer.OrdinalIgnoreCase) {
        "appearance", "caret", "caret-color", "caret-shape", "caret-animation", "color-adjust", "contain", "cursor", "font-display",
        "font-optical-sizing", "font-smooth", "font-synthesis", "forced-color-adjust", "ime-mode", "interactivity",
        "interpolate-size", "outline-offset", "overflow-anchor", "pointer-events", "print-color-adjust",
        "reading-flow", "reading-order", "resize", "speak", "speak-as", "text-rendering", "text-size-adjust", "touch-action",
        "user-select", "will-change", "word-boundary-detection"
    };
    private static readonly string[] StaticallyInertPrefixes = {
        "animation", "contain-intrinsic-", "cue", "interest-", "mso-", "nav-", "overscroll-", "pause", "rest", "scroll", "scrollbar-",
        "timeline-", "transition", "view-timeline", "view-transition", "voice-"
    };

    /// <summary>An authored declaration that has no effect here, although a browser may honour it.</summary>
    private readonly record struct IgnoredDeclaration(string Property, string Value, bool IsImportant);

    /// <summary>
    /// Finds the authored declarations of a rule that the style engine drops although a browser may honour them: properties
    /// it does not know, and function values of known properties that it does not understand. A declaration that another
    /// one of the same rule overrides is left out.
    /// </summary>
    private static IReadOnlyList<IgnoredDeclaration>? FindIgnoredDeclarations(
        IReadOnlyList<OfficeIMO.Html.Css.HtmlCssDeclaration> declarations) {
        Dictionary<string, (IgnoredDeclaration Declaration, int Index)>? ignored = null;
        for (int index = 0; index < declarations.Count; index++) {
            OfficeIMO.Html.Css.HtmlCssDeclaration declaration = declarations[index];
            if (!IsIgnoredDeclaration(declaration, out string name, out string value)) continue;
            ignored ??= new Dictionary<string, (IgnoredDeclaration, int)>(StringComparer.Ordinal);
            if (ignored.TryGetValue(name, out var earlier) ? earlier.Declaration.IsImportant && !declaration.IsImportant
                : ignored.Count >= MaximumIgnoredDeclarations) continue;
            ignored[name] = (new IgnoredDeclaration(name, value.Length <= MaximumIgnoredValueLength ? value : value.Substring(0, MaximumIgnoredValueLength),
                declaration.IsImportant), index);
        }
        if (ignored == null) return null;
        for (int index = 0; index < declarations.Count && ignored.Count > 0; index++) {
            OfficeIMO.Html.Css.HtmlCssDeclaration declaration = declarations[index];
            string name = RestoreManagedDeclarationName(declaration.Name).ToLowerInvariant();
            if (!ignored.TryGetValue(name, out var dropped) || dropped.Index == index
                || (declaration.IsImportant == dropped.Declaration.IsImportant ? index < dropped.Index : !declaration.IsImportant)) continue;
            string value = RestoreProtectedDeclarationValue(StripCssCommentsOutsideStrings(declaration.ValueText)).Trim();
            if (HasNoEffectAsUnsupportedValue(value) || SupportedProperties.Contains(name) && (HtmlCssCustomPropertyResolver.ContainsVarFunction(value)
                || IsSupportedDeclarationValue(name, HtmlCssValueFunctions.FoldNumericMath(value)))) ignored.Remove(name);
        }
        return ignored.Count == 0 ? null : ignored.Values.Select(item => item.Declaration).ToArray();
    }

    private static bool IsIgnoredDeclaration(OfficeIMO.Html.Css.HtmlCssDeclaration declaration, out string name, out string value) {
        name = RestoreManagedDeclarationName(declaration.Name);
        value = string.Empty;
        if (name.Length == 0 || name.StartsWith("--", StringComparison.Ordinal)) return false;
        bool supported = SupportedProperties.Contains(name);
        if (!supported && IsSilentlyIgnoredProperty(name) || supported && declaration.ValueText.IndexOf('(') < 0) return false;
        value = RestoreProtectedDeclarationValue(StripCssCommentsOutsideStrings(declaration.ValueText)).Trim();
        if (value.Length == 0 || HasNoEffectAsUnsupportedValue(value)
            || supported && (!UsesStandardFunction(value) || HtmlCssValueFunctions.UsesOnlySizeFunctions(value) || HtmlCssCustomPropertyResolver.ContainsVarFunction(value)
                || IsSupportedDeclarationValue(name, HtmlCssValueFunctions.FoldNumericMath(value)))) return false;
        name = name.ToLowerInvariant();
        return true;
    }

    /// <summary>
    /// Keeps the dropped declarations of all rules that match one element, unless a declaration that has an effect wins
    /// the cascade over them.
    /// </summary>
    private static IReadOnlyList<KeyValuePair<string, string>>? ResolveIgnoredDeclarations(IReadOnlyList<StyleRule> matchedRules,
        IReadOnlyList<IgnoredDeclaration>? inline, IReadOnlyDictionary<string, CascadedProperty> properties) {
        Dictionary<string, string>? effective = null;
        foreach (StyleRule rule in matchedRules) Add(rule.IgnoredDeclarations, rule.Specificity, rule.Order, rule.LayerOrder);
        Add(inline, Specificity.Inline, int.MaxValue, null);
        return effective?.ToArray();

        void Add(IReadOnlyList<IgnoredDeclaration>? declarations, Specificity specificity, int order, CascadeLayerOrder? layerOrder) {
            if (declarations == null) return;
            foreach (IgnoredDeclaration declaration in declarations) {
                // Declarations of the same rule were compared before, so the dropped one counts as the last of its rule.
                if (properties.TryGetValue(GetCanonicalPropertyName(declaration.Property), out CascadedProperty? winner)
                    && !ShouldReplace(winner, declaration.IsImportant, specificity, order, layerOrder, int.MaxValue)) continue;
                effective ??= new Dictionary<string, string>(StringComparer.Ordinal);
                if (effective.Count < MaximumIgnoredDeclarations || effective.ContainsKey(declaration.Property)) effective[declaration.Property] = declaration.Value;
            }
        }
    }

    internal static bool IsSupportedProperty(string name) => SupportedProperties.Contains(name);

    private static bool IsSilentlyIgnoredProperty(string name) {
        // Vendor extensions and browser hacks, except the prefixed properties that change how Chromium paints a page.
        if (!char.IsLetter(name[0])) {
            return !name.Equals("-webkit-box-reflect", StringComparison.OrdinalIgnoreCase)
                && !name.StartsWith("-webkit-mask-box-image", StringComparison.OrdinalIgnoreCase);
        }
        return StaticallyInertProperties.Contains(name)
            || StaticallyInertPrefixes.Any(prefix => name.StartsWith(prefix, StringComparison.OrdinalIgnoreCase));
    }

    private static bool HasNoEffectAsUnsupportedValue(string value) => IsCssWideKeyword(value)
        || value.Equals("none", StringComparison.OrdinalIgnoreCase)
        || value.Equals("auto", StringComparison.OrdinalIgnoreCase)
        || value.Equals("normal", StringComparison.OrdinalIgnoreCase);

    /// <summary>Whether the value calls a function that is not a vendor extension or an old browser filter.</summary>
    private static bool UsesStandardFunction(string value) {
        int open = value.IndexOf('(');
        int start = open;
        while (start > 0 && (char.IsLetterOrDigit(value[start - 1]) || value[start - 1] is '-' or '_' or '.' or ':')) start--;
        return start < open && value[start] != '-' && value.IndexOf(':', start, open - start) < 0
            && string.Compare(value, start, "expression", 0, open - start, StringComparison.OrdinalIgnoreCase) != 0;
    }
}
