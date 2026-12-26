using OfficeIMO.Markdown;

namespace OfficeIMO.Tests.MarkdownSuite;

internal static class CommonMarkHtmlComparison {
    public static MarkdownHtmlExportOptions CreatePlainHtmlOptions() {
        var options = new MarkdownHtmlExportOptions {
            Style = OfficeHtmlStyle.Plain,
            DocumentOutput = { DefaultStyles = OfficeHtmlStyleDelivery.None },
            ArticleClass = null
        };
        options.AdditionalAllowedLinkSchemes.AddRange(new[] {
            "a+b+c",
            "irc",
            "localhost",
            "made-up-scheme"
        });
        return options;
    }

    public static string Normalize(string html) => MarkdownSpecHtml.Normalize(html);
}
