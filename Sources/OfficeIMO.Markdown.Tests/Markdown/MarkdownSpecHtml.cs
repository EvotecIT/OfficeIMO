using System.Globalization;
using System.Text.RegularExpressions;

namespace OfficeIMO.Tests.MarkdownSuite;

/// <summary>
/// Brings specification HTML and exported HTML to one form. Only differences that cannot be seen in the parsed page
/// are removed: white space between block tags, void-tag and character-reference spelling, heading identifiers and
/// the task-list class names. Tags with their attributes and text inside <c>pre</c> are compared exactly.
/// </summary>
internal static class MarkdownSpecHtml {
    private const string BlockTags = "p|h[1-6]|ul|ol|li|blockquote|table|thead|tbody|tr|td|th|hr|pre|div|section";

    public static string Normalize(string html) {
        if (string.IsNullOrEmpty(html)) {
            return string.Empty;
        }

        html = html.Replace("\r\n", "\n");
        html = Regex.Replace(html, "<h([1-6])\\s+id=\"[^\"]*\">", "<h$1>", RegexOptions.CultureInvariant);
        html = Regex.Replace(html, "<(br|hr)\\s*/?>", "<$1 />", RegexOptions.CultureInvariant);
        html = Regex.Replace(html, "<input[^>]*>", static match =>
            "<input"
            + (Regex.IsMatch(match.Value, "\\bchecked\\b(?!box)", RegexOptions.CultureInvariant) ? " checked" : string.Empty)
            + (Regex.IsMatch(match.Value, "\\bdisabled\\b", RegexOptions.CultureInvariant) ? " disabled" : string.Empty)
            + " />", RegexOptions.CultureInvariant);
        html = html
            .Replace(" class=\"contains-task-list\"", string.Empty)
            .Replace(" class=\"task-list-item\"", string.Empty);
        html = Regex.Replace(html, "&#(?:[xX]([0-9a-fA-F]+)|([0-9]+));", static match => char.ConvertFromUtf32(
            match.Groups[1].Success
                ? int.Parse(match.Groups[1].Value, NumberStyles.HexNumber, CultureInfo.InvariantCulture)
                : int.Parse(match.Groups[2].Value, CultureInfo.InvariantCulture)), RegexOptions.CultureInvariant);

        var result = new StringBuilder(html.Length);
        int position = 0;
        foreach (Match pre in Regex.Matches(html, "<pre[ >].*?</pre>", RegexOptions.Singleline | RegexOptions.CultureInvariant)) {
            result.Append(CollapseLayoutWhitespace(html.Substring(position, pre.Index - position))).Append(pre.Value);
            position = pre.Index + pre.Length;
        }

        return result.Append(CollapseLayoutWhitespace(html.Substring(position))).ToString().Trim(' ', '\n');
    }

    private static string CollapseLayoutWhitespace(string html) {
        html = Regex.Replace(html, "(<br />|-->)\n", "$1", RegexOptions.CultureInvariant);
        html = Regex.Replace(html, "<!--(?:-?>|.*?-->)|<(?:\"[^\"]*\"|'[^']*'|[^>\"'])*>|[ \t\n]+",
            static match => match.Value[0] == '<' ? match.Value : " ", RegexOptions.Singleline | RegexOptions.CultureInvariant);
        return Regex.Replace(html, " ?(</?(?:" + BlockTags + ")(?: [^>]*)?/?>) ?", "$1", RegexOptions.CultureInvariant);
    }
}
