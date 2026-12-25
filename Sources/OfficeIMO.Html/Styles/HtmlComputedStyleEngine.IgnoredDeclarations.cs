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

    /// <summary>
    /// Finds the authored declarations of a rule that the style engine drops although a browser may honour them: properties
    /// it does not know, and function values of known properties that it does not understand.
    /// </summary>
    private static IReadOnlyList<KeyValuePair<string, string>>? FindIgnoredDeclarations(
        IEnumerable<OfficeIMO.Html.Css.HtmlCssDeclaration> declarations) {
        List<KeyValuePair<string, string>>? ignored = null;
        foreach (OfficeIMO.Html.Css.HtmlCssDeclaration declaration in declarations) {
            string name = RestoreManagedDeclarationName(declaration.Name);
            if (name.Length == 0 || name.StartsWith("--", StringComparison.Ordinal)) continue;
            bool supported = SupportedProperties.Contains(name);
            if (!supported && IsSilentlyIgnoredProperty(name)) continue;
            if (supported && declaration.ValueText.IndexOf('(') < 0) continue;
            string value = RestoreProtectedDeclarationValue(StripCssCommentsOutsideStrings(declaration.ValueText)).Trim();
            if (value.Length == 0 || HasNoEffectAsUnsupportedValue(value)
                || supported && (!UsesStandardFunction(value) || HtmlCssValueFunctions.UsesOnlySizeFunctions(value) || HtmlCssCustomPropertyResolver.ContainsVarFunction(value)
                    || IsSupportedDeclarationValue(name, HtmlCssValueFunctions.FoldNumericMath(value)))) continue;
            ignored ??= new List<KeyValuePair<string, string>>();
            ignored.Add(new KeyValuePair<string, string>(name.ToLowerInvariant(),
                value.Length <= MaximumIgnoredValueLength ? value : value.Substring(0, MaximumIgnoredValueLength)));
            if (ignored.Count >= MaximumIgnoredDeclarations) break;
        }
        return ignored;
    }

    /// <summary>Combines the dropped declarations of all rules that match one element. The last declaration of a property counts.</summary>
    private static IReadOnlyList<KeyValuePair<string, string>>? MergeIgnoredDeclarations(
        IReadOnlyList<KeyValuePair<string, string>>? first, IReadOnlyList<KeyValuePair<string, string>>? second) {
        if (first == null || second == null) return first ?? second;
        if (first.Count >= MaximumIgnoredDeclarations) return first;
        return first.Where(item => !second.Any(later => later.Key == item.Key)).Concat(second).Take(MaximumIgnoredDeclarations).ToArray();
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
