using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Html;
using OfficeIMO.Word;
using OfficeIMO.Word.Html;
using Xunit;
using M = DocumentFormat.OpenXml.Math;

namespace OfficeIMO.Tests;

public sealed class HtmlWordToHtmlLinkSafetyTests {
    private const string UnsafeLinkDiagnostic = "unsafe-link-dropped";

    [Theory]
    [InlineData("javascript:alert(1)")]
    [InlineData("vbscript:msgbox(1)")]
    [InlineData("data:text/html,<script>alert(1)</script>")]
    public void UnsafeHyperlinkKeepsItsTextWithoutTheLink(string url) {
        using WordDocument document = WordDocument.Create();
        document.AddParagraph().AddHyperlink("Click", new Uri(url));
        var options = new WordHtmlExportOptions();

        HtmlTextConversionResult result = document.ConvertToHtmlWithEvidence(options);
        string html = result.RequireValue();

        Assert.Contains("Click", html, StringComparison.Ordinal);
        Assert.DoesNotContain("<a ", html, StringComparison.OrdinalIgnoreCase);
        Assert.Contains(result.Report.Diagnostics, diagnostic => diagnostic.Code == UnsafeLinkDiagnostic);
    }

    [Fact]
    public void WebHyperlinkIsKept() {
        using WordDocument document = WordDocument.Create();
        document.AddParagraph().AddHyperlink("Site", new Uri("https://example.com/page"));
        var options = new WordHtmlExportOptions();

        HtmlTextConversionResult result = document.ConvertToHtmlWithEvidence(options);
        string html = result.RequireValue();

        Assert.Contains("href=\"https://example.com/page\"", html, StringComparison.Ordinal);
        Assert.DoesNotContain(result.Report.Diagnostics, diagnostic => diagnostic.Code == UnsafeLinkDiagnostic);
    }

    [Fact]
    public void UnsafeHyperlinkAroundAnEquationKeepsTheEquationWithoutTheLink() {
        using WordDocument created = WordDocument.Create();
        created.AddParagraph();
        using WordDocument document = WordPackageXml.EditSavedAndLoad(created, package => {
            DocumentFormat.OpenXml.Packaging.MainDocumentPart main = package.MainDocumentPart!;
            string relationship = main.AddHyperlinkRelationship(new Uri("javascript:alert(1)"), isExternal: true).Id;
            main.Document!.Body!.Elements<Paragraph>().Last()
                .Append(new Hyperlink(new M.OfficeMath(new M.Run(new M.Text("linked-only")))) { Id = relationship });
        });
        var options = new WordHtmlExportOptions();

        HtmlTextConversionResult result = document.ConvertToHtmlWithEvidence(options);
        string html = result.RequireValue();

        Assert.Contains("linked-only", html, StringComparison.Ordinal);
        Assert.DoesNotContain("javascript:", html, StringComparison.OrdinalIgnoreCase);
        Assert.Contains(result.Report.Diagnostics, diagnostic => diagnostic.Code == UnsafeLinkDiagnostic);
    }

    [Fact]
    public void UnsafeAdditionalLinkTagIsDropped() {
        using WordDocument document = WordDocument.Create();
        document.AddParagraph("Body");
        var options = new WordHtmlExportOptions();
        options.AdditionalLinkTags.Add(new WordHtmlLinkTag("stylesheet", "javascript:alert(1)"));
        options.AdditionalLinkTags.Add(new WordHtmlLinkTag("stylesheet", "https://example.com/site.css"));

        HtmlTextConversionResult result = document.ConvertToHtmlWithEvidence(options);
        string html = result.RequireValue();

        Assert.DoesNotContain("javascript:", html, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("https://example.com/site.css", html, StringComparison.Ordinal);
        Assert.Contains(result.Report.Diagnostics, diagnostic => diagnostic.Code == UnsafeLinkDiagnostic);
    }

    [Fact]
    public void EveryTableOfContentsListsItsHeadings() {
        using WordDocument document = WordDocument.Create();
        document.AddTableOfContents();
        document.AddParagraph("First").Style = WordParagraphStyle.Heading1;
        document.AddParagraph("Second").Style = WordParagraphStyle.Heading1;
        document.AddTableOfContents();

        string html = document.ToHtml();

        Assert.Equal(2, CountOccurrences(html, ">First</a>"));
        Assert.Equal(2, CountOccurrences(html, ">Second</a>"));
    }

    private static int CountOccurrences(string text, string value) =>
        (text.Length - text.Replace(value, string.Empty).Length) / value.Length;
}
