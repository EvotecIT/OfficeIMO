namespace OfficeIMO.Markdown;

/// <summary>
/// Identifies inline HTML elements whose content is a replaced or embedded object (pictures, frames,
/// media, plugins, canvases, vector and math islands, form controls) rather than text, so a renderer
/// that reads only the Markdown text can tell what it leaves out.
/// </summary>
internal static class MarkdownHtmlEmbeddedContent {
    internal static bool IsEmbeddedContentTag(string? tagName) => tagName?.ToLowerInvariant() is
        "img" or "picture" or "iframe" or "frame" or "object" or "embed" or "video" or "audio" or "canvas" or
        "svg" or "math" or "input" or "select" or "textarea" or "button";

    /// <summary>Returns the element name when raw inline HTML opens an embedded-content element.</summary>
    internal static bool TryGetOpeningEmbeddedContentTag(string? html, out string tagName) {
        tagName = string.Empty;
        if (string.IsNullOrEmpty(html) || html![0] != '<' || html.Length < 2 || !char.IsLetter(html[1])) return false;
        int end = 1;
        while (end < html.Length && (char.IsLetterOrDigit(html[end]) || html[end] == '-')) end++;
        string name = html.Substring(1, end - 1);
        if (!IsEmbeddedContentTag(name)) return false;
        tagName = name.ToLowerInvariant();
        return true;
    }
}
