using System.Text;
using OfficeIMO.Html;
using OfficeIMO.Html.Css;

namespace OfficeIMO.Mobi;

/// <summary>Projects static CSS while rewriting resource tokens to local EPUB paths.</summary>
internal sealed class Kf8ReadStyles(Func<string, bool, string?> resolve, Action omitted, CancellationToken token,
    Func<string, string>? rewriteSelector = null) {
    private static readonly HtmlCssSyntaxOptions Options = new() {
        MaxNestingDepth = 32, MaxSyntaxNodes = 50_000, MaxTokens = 100_000
    };

    internal string Rewrite(string css, bool inline = false) {
        try {
            HtmlCssSyntaxDocument syntax = inline ? HtmlCssSyntaxParser.ParseStyleBlock(css, Options, token)
                : HtmlCssSyntaxParser.ParseStyleSheet(css.TrimStart('\uFEFF'), Options, token);
            var result = new StringBuilder(css.Length);
            Write(syntax.Contents, result);
            return result.ToString();
        } catch (HtmlLimitExceededException exception) when (exception.Owner == OfficeLimitOwners.CssSyntax) {
            omitted();
            return string.Empty;
        }
    }

    private void Write(IReadOnlyList<HtmlCssSyntaxNode> nodes, StringBuilder output, bool fontFace = false) {
        foreach (var node in nodes) {
            token.ThrowIfCancellationRequested();
            switch (node) {
                case HtmlCssAtRule at when at.IsStatement && at.Name.Equals("charset", StringComparison.OrdinalIgnoreCase):
                    continue;
                case HtmlCssAtRule at when at.IsStatement && at.Name.Equals("import", StringComparison.OrdinalIgnoreCase):
                    if (WriteImport(at, output)) continue;
                    break;
                case HtmlCssAtRule at when at.Block is { IsClosed: true } &&
                    at.Name.ToLowerInvariant() is "media" or "page" or "font-face" or "supports":
                    output.Append('@').Append(at.Name).Append(' ').Append(at.PreludeText).Append('{');
                    Write(at.Contents, output, at.Name.Equals("font-face", StringComparison.OrdinalIgnoreCase));
                    output.Append('}');
                    continue;
                case HtmlCssQualifiedRule rule when rule.Block is { IsClosed: true }:
                    string selector = rule.PreludeText;
                    output.Append(rewriteSelector?.Invoke(selector) ?? selector).Append('{');
                    Write(rule.Contents, output);
                    output.Append('}');
                    continue;
                case HtmlCssDeclaration declaration:
                    string name = declaration.Name;
                    // Reconstruct from decoded tokens whose names are safe to serialize as identifiers.
                    if (name.Length == 0 || !name.All(IsNameCharacter) ||
                        name.ToLowerInvariant() is "behavior" or "-ms-behavior" or "-moz-binding")
                        break;
                    string? value = fontFace && name.Equals("src", StringComparison.OrdinalIgnoreCase)
                        ? RewriteFontSources(declaration.Values) : RewriteValues(declaration.Values);
                    if (value == null) break;
                    output.Append(name).Append(':').Append(value).Append(';');
                    continue;
            }
            omitted();
        }
    }

    private bool WriteImport(HtmlCssAtRule rule, StringBuilder output) {
        int i = 0;
        var prelude = rule.Prelude;
        while (i < prelude.Count && IsTrivia(prelude[i])) i++;
        if (i == prelude.Count) return false;
        string? href = prelude[i] is HtmlCssTokenValue { Token.Kind: HtmlCssTokenKind.String } text
            ? text.Token.Value : ReadUrl(prelude[i]);
        if (href == null || resolve(href, true) is not { } target) return false;
        output.Append("@import url(\"").Append(target).Append("\")");
        for (i++; i < prelude.Count; i++) output.Append(prelude[i].GetText());
        output.Append(';');
        return true;
    }

    private string? RewriteFontSources(IReadOnlyList<HtmlCssComponentValue> values) {
        var kept = new List<string>();
        var source = new List<HtmlCssComponentValue>();
        int rejected = 0;
        foreach (var value in values) {
            if (value is HtmlCssTokenValue { Token.Kind: HtmlCssTokenKind.Comma }) FinishSource();
            else source.Add(value);
        }
        FinishSource();
        if (kept.Count == 0) return null;
        if (rejected != 0) omitted();
        return string.Join(", ", kept);

        void FinishSource() {
            string? rewritten = RewriteValues(source)?.Trim();
            if (string.IsNullOrEmpty(rewritten)) rejected++;
            else kept.Add(rewritten!);
            source.Clear();
        }
    }

    private string? RewriteValues(IReadOnlyList<HtmlCssComponentValue> values, bool math = false) {
        var result = new StringBuilder();
        foreach (var component in values) {
            if (ReadUrl(component) is { } source) {
                if (resolve(source, false) is not { } target) return null;
                result.Append("url(\"").Append(target).Append("\")");
            } else if (component is HtmlCssFunctionValue function) {
                string name = function.Name;
                // String-based image URLs and executable legacy functions are outside this static profile.
                string normalizedName = name.ToLowerInvariant();
                if (!function.IsClosed || !name.All(IsNameCharacter) ||
                    normalizedName is "url" or "expression" or "image" or "image-set" or "-webkit-image-set" or "src")
                    return null;
                string? children = RewriteValues(function.Values, normalizedName is "calc" or "min" or "max" or "clamp");
                if (children == null) return null;
                result.Append(name).Append('(').Append(children).Append(')');
            } else if (math && component is HtmlCssSimpleBlock { IsClosed: true, OpeningKind: HtmlCssTokenKind.OpenParenthesis } group) {
                string? children = RewriteValues(group.Values, math: true);
                if (children == null) return null;
                result.Append('(').Append(children).Append(')');
            } else if (component is HtmlCssSimpleBlock ||
                component is HtmlCssTokenValue { Token.Kind: HtmlCssTokenKind.BadUrl or HtmlCssTokenKind.BadString }) {
                return null;
            } else {
                result.Append(component.GetText());
            }
        }
        return result.ToString();
    }

    private static string? ReadUrl(HtmlCssComponentValue value) {
        if (value is HtmlCssTokenValue { Token.Kind: HtmlCssTokenKind.Url } url) return url.Token.Value;
        if (value is HtmlCssFunctionValue { IsClosed: true } function &&
            function.Name.Equals("url", StringComparison.OrdinalIgnoreCase)) {
            var arguments = function.Values.Where(part => !IsTrivia(part)).Take(2).ToArray();
            if (arguments.Length == 1 && arguments[0] is HtmlCssTokenValue { Token.Kind: HtmlCssTokenKind.String } text)
                return text.Token.Value;
        }
        return null;
    }

    private static bool IsTrivia(HtmlCssComponentValue value) =>
        value is HtmlCssTokenValue { Token.Kind: HtmlCssTokenKind.Whitespace or HtmlCssTokenKind.Comment };

    private static bool IsNameCharacter(char c) => c is '-' or '_' or >= '0' and <= '9' or >= 'a' and <= 'z' or >= 'A' and <= 'Z';
}
