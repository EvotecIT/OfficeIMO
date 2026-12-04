using OfficeIMO.Markdown;
using OfficeIMO.Markdown.Pdf;
using Xunit;

namespace OfficeIMO.Tests.MarkdownSuite;

public sealed class Markdown_Pdf_Content_Omission_Tests {
    private const string Png = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==";

    [Theory]
    [InlineData("text <img src=\"" + Png + "\" alt=\"logo\"> more\n", "img")]
    [InlineData("text <iframe src=\"https://example.com\"></iframe> more\n", "iframe")]
    [InlineData("text <video src=\"clip.mp4\"></video> more\n", "video")]
    [InlineData("| a |\n|---|\n| <img src=\"" + Png + "\" alt=\"cell\"> |\n", "img")]
    public void Pdf_reports_inline_html_embedded_content_as_omitted(string markdown, string tagName) {
        OfficeConversionReport report = Export(markdown);

        OfficeDiagnostic diagnostic = Assert.Single(report.Diagnostics, item => item.Code == OfficeDiagnosticCodes.HtmlEmbeddedContentSkipped);
        Assert.Equal(OfficeConversionLossKind.Omission, diagnostic.LossKind);
        Assert.Equal(tagName, diagnostic.Location);
        Assert.True(report.HasLoss);
    }

    [Theory]
    [InlineData("| a | b |\n|---|---|\n| ![alt](" + Png + ") | x |\n")]
    [InlineData("| a |\n|---|\n| [![badge](" + Png + ")](https://example.com) |\n")]
    [InlineData("- item ![alt](" + Png + ") more\n")]
    public void Pdf_reports_images_in_text_runs_written_as_alternative_text(string markdown) {
        OfficeConversionReport report = Export(markdown);

        OfficeDiagnostic diagnostic = Assert.Single(report.Diagnostics, item => item.Code == "InlineImageAsText");
        Assert.Equal(OfficeConversionLossKind.Approximation, diagnostic.LossKind);
    }

    [Theory]
    [InlineData("text <span>kept</span> <br> more\n")]
    [InlineData("text ![drawn](" + Png + ") more\n")]
    public void Pdf_does_not_report_text_html_or_drawn_images(string markdown) {
        OfficeConversionReport report = Export(markdown);

        Assert.DoesNotContain(report.Diagnostics, item => item.Code == OfficeDiagnosticCodes.HtmlEmbeddedContentSkipped || item.Code == "InlineImageAsText");
    }

    private static OfficeConversionReport Export(string markdown) {
        MarkdownDocument.Parse(markdown).ToPdf(new MarkdownPdfExportOptions(), out OfficeConversionReport report).ToBytes();
        return report;
    }
}
