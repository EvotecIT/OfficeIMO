using AngleSharp.Css.Dom;
using AngleSharp.Css.Parser;

namespace OfficeIMO.Html;

/// <summary>
/// Reuses the provider CSS parsers on each thread. Constructing a parser builds a new browsing
/// context with its CSS configuration and declaration factories, which cost more than parsing a
/// shorthand value, and the style engine parses one for every font, background and grid
/// declaration. A parser keeps no state between parses; each thread keeps its own because
/// provider events and contexts are not documented as thread-safe.
/// </summary>
internal static class HtmlCssProviderParsers {
    /// <summary>
    /// The deepest bracket nesting handed to the provider. It parses rules, functions and conditions recursively
    /// without a limit of its own, and running out of stack ends the process instead of raising an exception.
    /// </summary>
    internal const int MaxNestingDepth = 512;

    [ThreadStatic] private static CssParser? _declarations;
    [ThreadStatic] private static CssParser? _stylesheets;
    [ThreadStatic] private static CssSelectorParser? _selectors;

    /// <summary>Parses declarations with the default options, which drop unknown declarations.</summary>
    internal static ICssStyleDeclaration? ParseDeclaration(string css) {
        ThrowIfNestedTooDeeply(css);
        return (_declarations ??= new CssParser()).ParseDeclaration(ReplaceNulls(css));
    }

    /// <summary>Parses a stylesheet with the default options, which drop unknown declarations.</summary>
    internal static ICssStyleSheet ParseStyleSheet(string css) {
        ThrowIfNestedTooDeeply(css);
        return (_declarations ??= new CssParser()).ParseStyleSheet(ReplaceNulls(css));
    }

    /// <summary>Parses author stylesheet rules, keeping unknown declarations.</summary>
    internal static ICssStyleSheet ParseStyleSheetWithUnknownDeclarations(string css) {
        ThrowIfNestedTooDeeply(css);
        return (_stylesheets ??= new CssParser(new CssParserOptions { IsIncludingUnknownDeclarations = true })).ParseStyleSheet(ReplaceNulls(css));
    }

    /// <summary>Whether the provider can read a selector, and so match it.</summary>
    internal static bool CanParseSelector(string selector) {
        ThrowIfNestedTooDeeply(selector);
        return (_selectors ??= new CssSelectorParser()).ParseSelector(selector) != null;
    }

    /// <summary>
    /// Replaces NUL characters as CSS input preprocessing requires. The provider accepts them, then fails when it
    /// writes a string that holds one. The text keeps its length.
    /// </summary>
    internal static string ReplaceNulls(string css) => css.Replace('\0', '\uFFFD');

    /// <summary>Refuses CSS, or a selector, that the provider would have to follow deeper than <see cref="MaxNestingDepth"/>.</summary>
    internal static void ThrowIfNestedTooDeeply(string css) {
        if (HtmlCssRuleBlockScanner.IsNestedDeeperThan(css, MaxNestingDepth)) ThrowIfDeeperThanSupported(MaxNestingDepth + 1);
    }

    /// <summary>Refuses a recursion that reached a level deeper than <see cref="MaxNestingDepth"/>.</summary>
    internal static void ThrowIfDeeperThanSupported(int depth) {
        if (depth <= MaxNestingDepth) return;
        throw HtmlDomLimit.Exceeded(HtmlConversionDiagnosticCodes.CssNestingDepthLimitExceeded,
            "CSS processing exceeded the configured conversion complexity limit.",
            nameof(HtmlConversionLimits.MaxCssNestingDepth), depth, MaxNestingDepth);
    }
}
