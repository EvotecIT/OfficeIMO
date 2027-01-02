using AngleSharp.Dom;
using AngleSharp.Html.Dom;
using System.Text;
using System.Text.RegularExpressions;

namespace OfficeIMO.Html;

/// <summary>
/// Shared resource discovery and policy planning for OfficeIMO HTML workflows.
/// </summary>
public static partial class HtmlResourcePipeline {
    private const int MaxCustomPropertyResolutionDepth = 8;
    private const string ResourceSelector = "image, meta[http-equiv], [src], [srcset], [href], [xlink\\:href], [data], [data-src], [data-original], [data-original-src], [data-lazy-src], [data-srcset], [data-original-srcset], [data-lazy-srcset], [poster], [data-poster], [action], [formaction], [background], [cite], [srcdoc], [imagesrcset]";
    // An escape or a non-ASCII letter can match more than one alternative. Commit to the name once, so a
    // name that no colon follows cannot be split again in every possible way.
    private const string CssCustomPropertyNamePattern = "--(?>(?:\\\\[0-9A-Fa-f]{1,6}\\s?|\\\\[^\\r\\n\\f]|[\\p{L}\\p{N}_-]|[^\\x00-\\x7F])+)";
    // The colon is optional and callers check its group: a name without one is consumed as a whole
    // instead of being scanned again from every "--" inside it.
    private const string CssCustomPropertyDeclarationPattern = "(?<name>" + CssCustomPropertyNamePattern + ")(?:[\\s\\u0001]*(?<colon>:))?";
    // Compiled regexes are emitted and jitted on first use, which every fresh process pays for;
    // the source generator builds the same matcher at compile time.
    // A bare CSS URL ends at an unescaped parenthesis. Commit to its contents once so an
    // incomplete function cannot cause repeated scans of the remainder of the declaration.
    // Plain characters are matched as runs, because an embedded font is one very long run.
    private const string CssUrlPattern = "(?<name>(?:[uU]|\\\\0{0,4}(?:75|55)\\s?|\\\\[uU])(?:[rR]|\\\\0{0,4}(?:72|52)\\s?|\\\\[rR])(?:[lL]|\\\\0{0,4}(?:6[cC]|4[cC])\\s?|\\\\[lL]))\\((?>\\s*)(?:\"(?<url>(?>(?:[^\"\\\\]+|\\\\[\\s\\S])*))\"|'(?<url>(?>(?:[^'\\\\]+|\\\\[\\s\\S])*))'|(?<url>(?>(?:[^()'\"\\\\]+|\\\\[\\s\\S])+)))\\s*\\)";
#if NET7_0_OR_GREATER
    [GeneratedRegex(CssUrlPattern, RegexOptions.IgnoreCase | RegexOptions.CultureInvariant)]
    private static partial Regex CssUrlExpressionGenerated();
    internal static Regex CssUrlExpression => CssUrlExpressionGenerated();
#else
    internal static readonly Regex CssUrlExpression = new Regex(CssUrlPattern, RegexOptions.IgnoreCase | RegexOptions.CultureInvariant | RegexOptions.Compiled);
#endif
    // Compiled regexes are emitted and jitted on first use, which every fresh process pays for;
    // the source generator builds the same matcher at compile time.
#if NET7_0_OR_GREATER
    [GeneratedRegex("(?<nameToken>(?:[vV]|\\\\0{0,4}(?:76|56)\\s?|\\\\[vV])(?:[aA]|\\\\0{0,4}(?:61|41)\\s?|\\\\[aA])(?:[rR]|\\\\0{0,4}(?:72|52)\\s?|\\\\[rR]))\\(\\s*(?<name>" + CssCustomPropertyNamePattern + ")", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant)]
    private static partial Regex CssVarExpressionGenerated();
    private static Regex CssVarExpression => CssVarExpressionGenerated();
#else
    private static readonly Regex CssVarExpression = new Regex("(?<nameToken>(?:[vV]|\\\\0{0,4}(?:76|56)\\s?|\\\\[vV])(?:[aA]|\\\\0{0,4}(?:61|41)\\s?|\\\\[aA])(?:[rR]|\\\\0{0,4}(?:72|52)\\s?|\\\\[rR]))\\(\\s*(?<name>" + CssCustomPropertyNamePattern + ")", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant | RegexOptions.Compiled);
#endif
    // Compiled regexes are emitted and jitted on first use, which every fresh process pays for;
    // the source generator builds the same matcher at compile time.
#if NET7_0_OR_GREATER
    [GeneratedRegex(CssCustomPropertyDeclarationPattern, RegexOptions.IgnoreCase | RegexOptions.CultureInvariant)]
    private static partial Regex CssCustomPropertyDeclarationExpressionGenerated();
    private static Regex CssCustomPropertyDeclarationExpression => CssCustomPropertyDeclarationExpressionGenerated();
#else
    private static readonly Regex CssCustomPropertyDeclarationExpression = new Regex(CssCustomPropertyDeclarationPattern, RegexOptions.IgnoreCase | RegexOptions.CultureInvariant | RegexOptions.Compiled);
#endif
    // Compiled regexes are emitted and jitted on first use, which every fresh process pays for;
    // the source generator builds the same matcher at compile time.
#if NET7_0_OR_GREATER
    [GeneratedRegex("\\(\\s*(?<name>max-width|max-height|width|height)\\s*:\\s*(?<value>[+-]?(?:\\d+\\.?\\d*|\\.\\d+))\\s*(?<unit>px|em|rem|vw|vh|vmin|vmax|cm|mm|in|pt|pc)?\\s*\\)", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant)]
    private static partial Regex MediaLengthFeatureExpressionGenerated();
    private static Regex MediaLengthFeatureExpression => MediaLengthFeatureExpressionGenerated();
#else
    private static readonly Regex MediaLengthFeatureExpression = new Regex("\\(\\s*(?<name>max-width|max-height|width|height)\\s*:\\s*(?<value>[+-]?(?:\\d+\\.?\\d*|\\.\\d+))\\s*(?<unit>px|em|rem|vw|vh|vmin|vmax|cm|mm|in|pt|pc)?\\s*\\)", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant | RegexOptions.Compiled);
#endif

    /// <summary>
    /// Parses raw HTML and builds a resource manifest.
    /// </summary>
    public static HtmlResourceManifest BuildManifest(string html, HtmlResourcePipelineOptions? options = null) {
        HtmlResourcePipelineOptions resolved = options ?? new HtmlResourcePipelineOptions();
        HtmlConversionLimits limits = resolved.Limits ?? HtmlConversionLimits.Default;
        limits.Validate();
        IHtmlDocument document = HtmlConversionDocument.ParseSourceDocumentForAnalysis(html, limits);
        return BuildManifest(document, resolved);
    }

    /// <summary>
    /// Builds a resource manifest from a parsed document.
    /// </summary>
    public static HtmlResourceManifest BuildManifest(Dom.HtmlDocument document, HtmlResourcePipelineOptions? options = null) {
        HtmlResourcePipelineOptions resolved = options ?? new HtmlResourcePipelineOptions();
        HtmlConversionLimits limits = resolved.Limits ?? HtmlConversionLimits.Default;
        Dom.HtmlDocument snapshot = HtmlConversionInputGuard.CaptureOwnedTree(document, limits, CancellationToken.None);
        return BuildManifest(NativeDomBridge.GetNativeDocument(snapshot), resolved);
    }

    internal static HtmlResourceManifest BuildManifest(IHtmlDocument document, HtmlResourcePipelineOptions? options = null) {
        ArgumentNullException.ThrowIfNull(document);

        options = options ?? new HtmlResourcePipelineOptions();
        HtmlConversionLimits limits = options.Limits ?? HtmlConversionLimits.Default;
        limits.Validate();
        HtmlConversionInputGuard.ValidateDocument(document, limits);
        HtmlCssRuleBlockScanner.ValidateDocument(document, limits);
        Uri? baseUri = HtmlDocumentParser.ResolveEffectiveBaseUri(document, options.BaseUri);
        var manifest = new HtmlResourceManifest();
        var preferredSets = new Dictionary<IDocument, string?>();
        var cssBudget = new HtmlCssProcessingBudget(limits, cancellationToken: options.CancellationToken);
        // XML may bind XLink to any prefix; qualified-name selectors miss such aliases.
        IEnumerable<IElement> candidates = document.QuerySelectorAll(ResourceSelector).Concat(document.All.Where(element =>
            element.HasAttribute("http://www.w3.org/1999/xlink", "href"))).Distinct();
        foreach (IElement element in candidates) {
            AddElementResources(manifest, element, baseUri, options, 0, preferredSets, cssBudget);
        }

        AddCssResources(manifest, document, baseUri, options, cssBudget);
        return manifest;
    }

    private static HtmlUrlPolicy GetResourceUrlPolicy(HtmlResourcePipelineOptions options) =>
        options.ResourceUrlPolicy ?? HtmlResourceUrlPolicy.Create(options.UrlPolicy);

}
