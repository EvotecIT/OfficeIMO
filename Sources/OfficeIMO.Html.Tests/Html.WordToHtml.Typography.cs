using AngleSharp.Html.Parser;
using OfficeIMO.Word;
using OfficeIMO.Word.Html;
using Xunit;

namespace OfficeIMO.Tests;

// Word's automatic hyphenation and kerning were not carried into HTML.
public class HtmlWordToHtmlTypography {
    [Fact]
    public void AutomaticHyphenationHyphenatesTheBodyAndAParagraphCanOptOut() {
        using var document = WordDocument.Create();
        document.Settings.AutoHyphenation = true;
        document.Settings.Language = "en-GB";
        document.AddParagraph("Hyphenated text");
        document.AddParagraph("Unhyphenated text").SuppressAutoHyphens = true;

        var html = new HtmlParser().ParseDocument(document.ToHtml());

        Assert.Equal("en-GB", html.DocumentElement.GetAttribute("lang"));
        Assert.Contains("body{-webkit-hyphens:auto;hyphens:auto}", html.Head!.TextContent, StringComparison.Ordinal);
        var paragraphs = html.QuerySelectorAll("p");
        Assert.Null(paragraphs[0].GetAttribute("style"));
        Assert.Equal("-webkit-hyphens:manual;hyphens:manual", paragraphs[1].GetAttribute("style"));
    }

    [Fact]
    public void DocumentWithoutHyphenationWritesNone() {
        using var document = WordDocument.Create();
        document.AddParagraph("Plain text").SuppressAutoHyphens = true;

        string html = document.ToHtml();

        Assert.DoesNotContain("hyphens", html, StringComparison.Ordinal);
    }

    [Fact]
    public void KernedRunIsKernedAgainstAnUnkernedBody() {
        using var document = WordDocument.Create();
        WordParagraph paragraph = document.AddParagraph("Plain ");
        WordParagraph kerned = paragraph.AddText("AV kerned");
        kerned.FontSize = OfficeLength.Points(20);
        kerned.KerningMinimumFontSize = OfficeLength.Points(14);
        WordParagraph small = paragraph.AddText(" AV small");
        small.KerningMinimumFontSize = OfficeLength.Points(14);

        var html = new HtmlParser().ParseDocument(document.ToHtml());

        Assert.Equal("font-kerning:none", html.Body!.GetAttribute("style"));
        var spans = html.QuerySelectorAll("p span[style*='font-kerning']");
        var span = Assert.Single(spans);
        Assert.Equal("AV kerned", span.TextContent);
        Assert.Contains("font-kerning:normal", span.GetAttribute("style"), StringComparison.Ordinal);
    }

    [Fact]
    public void DocumentWithoutKerningLeavesItToTheBrowser() {
        using var document = WordDocument.Create();
        document.AddParagraph("Plain text");

        Assert.DoesNotContain("font-kerning", document.ToHtml(), StringComparison.Ordinal);
    }
}
