using OfficeIMO.Markdown;

namespace OfficeIMO.Tests.MarkdownSuite;

internal static class GfmHtmlComparison {
    public static MarkdownHtmlExportOptions CreatePlainHtmlOptions() {
        MarkdownHtmlExportOptions options = MarkdownHtmlExportOptions.CreateGitHubFlavoredMarkdownProfile();
        options.AdditionalAllowedLinkSchemes.Add("xmpp");
        return options;
    }

    public static string Normalize(string html) => MarkdownSpecHtml.Normalize(html);
}
