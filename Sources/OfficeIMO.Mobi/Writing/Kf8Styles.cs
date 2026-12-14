using System.Text;
using OfficeIMO.Epub;
using OfficeIMO.Html;
using OfficeIMO.Html.Css;

namespace OfficeIMO.Mobi;

internal sealed class Kf8Styles(Kf8Resources resources, Action<string, string, string?> omit, CancellationToken token) {
    // Limit this writer to the reflowable KF8 subset rather than relying on a device to discard modern CSS.
    private static readonly HashSet<string> Supported = new(StringComparer.OrdinalIgnoreCase) {
        "background", "background-color", "background-image", "background-position", "background-repeat",
        "border", "border-bottom", "border-bottom-color", "border-bottom-style", "border-bottom-width",
        "border-collapse", "border-color", "border-left", "border-left-color", "border-left-style", "border-left-width",
        "border-right", "border-right-color", "border-right-style", "border-right-width", "border-spacing",
        "border-style", "border-top", "border-top-color", "border-top-style", "border-top-width", "border-width",
        "clear", "color", "direction", "display", "float", "font", "font-family", "font-size", "font-style",
        "font-variant", "font-weight", "height", "letter-spacing", "line-height", "list-style", "list-style-image",
        "list-style-position", "list-style-type", "margin", "margin-bottom", "margin-left", "margin-right", "margin-top",
        "max-height", "max-width", "min-height", "min-width", "orphans", "overflow-wrap", "padding", "padding-bottom", "padding-left",
        "padding-right", "padding-top", "page-break-after", "page-break-before", "page-break-inside", "src",
        "table-layout", "text-align", "text-decoration", "text-indent", "text-transform", "unicode-bidi", "vertical-align",
        "visibility", "white-space", "widows", "width", "word-spacing", "word-wrap"
    };

    internal string Rewrite(string css, string path, string? baseHref = null, bool inline = false) {
        var settings = new HtmlCssSyntaxOptions { MaxNestingDepth = 64, MaxSyntaxNodes = 100_000, MaxTokens = 200_000 };
        HtmlCssSyntaxDocument syntax;
        try {
            syntax = inline ? HtmlCssSyntaxParser.ParseStyleBlock(css, settings, token)
                : HtmlCssSyntaxParser.ParseStyleSheet(css, settings, token);
        } catch (HtmlLimitExceededException exception) when (exception.Owner == OfficeLimitOwners.CssSyntax) {
            omit("AZW3_CSS_LIMIT", "A stylesheet exceeded the bounded CSS syntax profile.", path);
            return string.Empty;
        }
        var output = new StringBuilder(css.Length);
        Write(syntax.Contents, output, path, baseHref, allowRules: !inline);
        return output.ToString();
    }

    private void Write(IReadOnlyList<HtmlCssSyntaxNode> nodes, StringBuilder output, string path, string? baseHref, bool allowRules) {
        foreach (HtmlCssSyntaxNode node in nodes) {
            token.ThrowIfCancellationRequested();
            switch (node) {
                case HtmlCssAtRule at when allowRules && at.IsStatement && at.Name.Equals("charset", StringComparison.OrdinalIgnoreCase):
                    break;
                case HtmlCssAtRule at when allowRules && at.Block is { IsClosed: true } &&
                    at.Name.ToLowerInvariant() is "media" or "page" or "font-face":
                    // Reconstruct from the parsed contents so unsupported rules cannot carry external URLs through.
                    output.Append('@').Append(at.Name).Append(' ').Append(at.PreludeText).Append('{');
                    Write(at.Contents, output, path, baseHref, allowRules: at.Name.Equals("media", StringComparison.OrdinalIgnoreCase));
                    output.Append('}');
                    break;
                case HtmlCssQualifiedRule rule when allowRules && rule.Block is { IsClosed: true }:
                    output.Append(rule.PreludeText).Append('{');
                    Write(rule.Contents, output, path, baseHref, allowRules: false);
                    output.Append('}');
                    break;
                case HtmlCssDeclaration declaration when Supported.Contains(declaration.Name):
                    string? value = declaration.Name.Equals("src", StringComparison.OrdinalIgnoreCase)
                        ? RewriteFontSources(declaration.Values, path, baseHref)
                        : RewriteValues(declaration.Values, path, baseHref, font: false);
                    string property = declaration.Name;
                    if (property.Equals("overflow-wrap", StringComparison.OrdinalIgnoreCase)) {
                        // KF8's legacy property carries the reflow wrapping intent of the EPUB baseline.
                        property = "word-wrap";
                        if (declaration.IsImportant && value != null)
                            value = value.Substring(0, value.LastIndexOf('!'));
                        value = value?.Trim().ToLowerInvariant() switch {
                            "normal" => "normal", "break-word" or "anywhere" => "break-word", _ => null
                        };
                        if (value != null && declaration.IsImportant) value += " !important";
                    }
                    if (value != null && !UnsupportedValue(property, value)) {
                        output.Append(property).Append(':').Append(value).Append(';');
                        break;
                    }
                    Report("CSS value for " + declaration.Name);
                    break;
                default:
                    Report(node is HtmlCssDeclaration other ? other.Name : node is HtmlCssAtRule otherRule ? "@" + otherRule.Name : "CSS syntax");
                    break;
            }
        }

        void Report(string feature) =>
            omit("AZW3_CSS_OMITTED", $"The reflowable KF8 CSS profile omitted {feature}.", path);
    }

    private string? RewriteFontSources(IReadOnlyList<HtmlCssComponentValue> values, string path, string? baseHref) {
        var retained = new List<string>();
        var source = new List<HtmlCssComponentValue>();
        int rejected = 0;
        foreach (HtmlCssComponentValue value in values) {
            if (value is HtmlCssTokenValue { Token.Kind: HtmlCssTokenKind.Comma }) FinishSource();
            else source.Add(value);
        }
        FinishSource();
        if (rejected != 0 && retained.Count != 0)
            omit("AZW3_FONT_SOURCE_OMITTED", "An unsupported font source alternative was omitted.", path);
        return retained.Count == 0 ? null : string.Join(", ", retained);

        void FinishSource() {
            string? embedded = RewriteValues(source, path, baseHref, font: true);
            if (string.IsNullOrWhiteSpace(embedded)) rejected++;
            else retained.Add(embedded!.Trim());
            source.Clear();
        }
    }

    private string? RewriteValues(IReadOnlyList<HtmlCssComponentValue> values, string path, string? baseHref, bool font) {
        var result = new StringBuilder();
        foreach (HtmlCssComponentValue component in values) {
            switch (component) {
                case HtmlCssFunctionValue function when function.Name.Equals("url", StringComparison.OrdinalIgnoreCase):
                    HtmlCssToken[] parts = function.Values.OfType<HtmlCssTokenValue>().Select(item => item.Token)
                        .Where(item => item.Kind is not (HtmlCssTokenKind.Comment or HtmlCssTokenKind.Whitespace)).ToArray();
                    if (!function.IsClosed || parts.Length != 1 || parts[0].Kind != HtmlCssTokenKind.String ||
                        !AddUrl(parts[0].Value)) return null;
                    break;
                case HtmlCssTokenValue { Token.Kind: HtmlCssTokenKind.Url } url:
                    if (!AddUrl(url.Token.Value)) return null;
                    break;
                case HtmlCssTokenValue { Token.Kind: HtmlCssTokenKind.BadUrl or HtmlCssTokenKind.BadString }:
                case HtmlCssSimpleBlock:
                    return null;
                case HtmlCssFunctionValue function when function.Name.ToLowerInvariant() is not ("rgb" or "rgba" or "hsl" or "hsla" or "format" or "local"):
                    return null;
                case HtmlCssFunctionValue function:
                    string? inner = RewriteValues(function.Values, path, baseHref, font);
                    if (inner == null || !function.IsClosed) return null;
                    result.Append(function.Name).Append('(').Append(inner).Append(')');
                    break;
                default:
                    result.Append(component.GetText());
                    break;
            }
        }
        return result.ToString();

        bool AddUrl(string? url) {
            if (url == null || resources.Embed(EpubReference.Resolve(path, baseHref, url), font) is not { } target) return false;
            result.Append("url(\"").Append(target).Append("\")");
            return true;
        }
    }

    private static bool UnsupportedValue(string name, string value) =>
        name.Equals("display", StringComparison.OrdinalIgnoreCase) &&
        !(value.Trim().ToLowerInvariant() is "none" or "block" or "inline" or "inline-block" or "list-item" or
            "table" or "table-row" or "table-cell" or "table-header-group" or "table-footer-group" or "table-row-group");
}
