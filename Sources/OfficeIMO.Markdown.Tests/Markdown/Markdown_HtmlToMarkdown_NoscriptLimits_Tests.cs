using OfficeIMO.Html;
using OfficeIMO.Markdown;
using OfficeIMO.Markdown.Html;
using System.Net;
using Xunit;

namespace OfficeIMO.Tests.MarkdownSuite;

public class Markdown_HtmlToMarkdown_NoscriptLimits_Tests {
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void NoscriptMarkup_MeetsTheDepthLimit(bool encoded) {
        string markup = DeepPicture(300);
        string html = "<div><img alt=\"a\"><noscript>" + (encoded ? WebUtility.HtmlEncode(markup) : markup) + "</noscript></div>";

        Assert.Throws<OfficeLimitExceededException>(() => Convert(html));
    }

    [Fact]
    public void NoscriptMarkup_FollowsTheConfiguredLimit() {
        string html = "<div><img alt=\"a\"><noscript>" + WebUtility.HtmlEncode(DeepPicture(300)) + "</noscript></div>";
        var options = new HtmlLoadOptions();
        options.Limits.MaxHtmlDepth = 400;

        HtmlConversionDocument.Parse(html, options).ToMarkdown().ToMarkdown();
    }

    [Theory]
    [InlineData("<img src=\"https://example.com/a.png\">", "https://example.com/a.png")]
    [InlineData("<picture><source srcset=\"https://example.com/b.webp\"><img src=\"https://example.com/a.png\"></picture>", "https://example.com/b.webp")]
    public void EveryImage_GetsTheNoscriptFallback(string markup, string expected) {
        string html = "<div><img alt=\"one\"><img alt=\"two\"><noscript>text</noscript><noscript>" + WebUtility.HtmlEncode(markup) + "</noscript></div>";

        string markdown = Convert(html);

        Assert.Contains("one", markdown, StringComparison.Ordinal);
        Assert.Contains("two", markdown, StringComparison.Ordinal);
        Assert.Equal(2, markdown.Split(new[] { expected }, StringSplitOptions.None).Length - 1);
    }

    [Fact]
    public void NoscriptInsideAFallback_IsNotFollowed() {
        string inner = "<picture><img alt=\"inner\"><noscript>" + WebUtility.HtmlEncode("<img src=\"https://example.com/a.png\">") + "</noscript></picture>";
        string html = "<div><p>before</p><img alt=\"outer\"><noscript>" + WebUtility.HtmlEncode(inner) + "</noscript></div>";

        string markdown = Convert(html);

        Assert.Contains("before", markdown, StringComparison.Ordinal);
        Assert.DoesNotContain("](https://example.com/a.png)", markdown, StringComparison.Ordinal);
    }

    [Fact(Timeout = 60_000)]
    public async Task ManyImagesAndNoscripts_AreConvertedInReasonableTime() {
        const int count = 20_000;
        string html = new StringBuilder("<div>").Insert(5, "<noscript>x</noscript>", count).Insert(5, "<img alt=\"a\">", count).Append("</div>").ToString();

        await Task.Run(() => Convert(html));
    }

    private static string DeepPicture(int depth) =>
        new StringBuilder("<picture></picture>").Insert(9, "</span>", depth).Insert(9, "<span>", depth).ToString();

    private static string Convert(string html) => HtmlConversionDocument.Parse(html).ToMarkdown().ToMarkdown();
}
