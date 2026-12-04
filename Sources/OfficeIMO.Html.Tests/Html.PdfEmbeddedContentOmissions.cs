using OfficeIMO.Html;
using OfficeIMO.Html.Pdf;
using PdfCore = OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Html.Tests;

public sealed class HtmlPdfEmbeddedContentOmissionTests {
    [Theory]
    [InlineData("<iframe src=\"https://example.com/page\" width=\"200\" height=\"100\"></iframe>")]
    [InlineData("<p>Clip <video src=\"clip.mp4\" width=\"200\" height=\"100\">fallback</video></p>")]
    [InlineData("<audio src=\"clip.mp3\" controls></audio>")]
    [InlineData("<object data=\"report.pdf\" type=\"application/pdf\" width=\"200\" height=\"100\">fallback</object>")]
    [InlineData("<p><embed src=\"plugin.swf\" width=\"200\" height=\"100\"></p>")]
    public void Pdf_reports_embedded_content_that_is_not_drawn(string body) {
        PdfCore.PdfDocumentConversionResult result = Convert(body);

        PdfCore.PdfConversionWarning warning = Assert.Single(result.Report.Warnings, item => item.Code == OfficeDiagnosticCodes.HtmlEmbeddedContentSkipped);
        Assert.Equal(OfficeConversionLossKind.Omission, warning.LossKind);
        Assert.True(result.HasLoss);
    }

    [Fact]
    public void Pdf_reports_each_unlabelled_embedded_element() {
        PdfCore.PdfDocumentConversionResult result = Convert(
            "<video src=\"one.mp4\" width=\"200\" height=\"100\"></video><video src=\"two.mp4\" width=\"200\" height=\"100\"></video>");

        Assert.Equal(2, result.Report.Warnings.Count(item => item.Code == OfficeDiagnosticCodes.HtmlEmbeddedContentSkipped));
    }

    [Theory]
    [InlineData("<iframe srcdoc=\"&lt;p&gt;Inner&lt;/p&gt;\" width=\"200\" height=\"100\"></iframe>")]
    [InlineData("<iframe src=\"about:blank\" width=\"200\" height=\"100\"></iframe>")]
    [InlineData("<video src=\"clip.mp4\" style=\"display:none\"></video>")]
    [InlineData("<canvas width=\"20\" height=\"20\">fallback</canvas>")]
    public void Pdf_does_not_report_rendered_hidden_or_script_only_content(string body) {
        PdfCore.PdfDocumentConversionResult result = Convert(body);

        Assert.DoesNotContain(result.Report.Warnings, item => item.Code == OfficeDiagnosticCodes.HtmlEmbeddedContentSkipped);
    }

    [Theory]
    [InlineData("<p>Tracked <iframe src=\"https://example.com/pixel\" style=\"visibility:hidden\"></iframe></p>")]
    [InlineData("<iframe src=\"https://example.com/pixel\" style=\"display:block;visibility:hidden\"></iframe>")]
    [InlineData("<div style=\"visibility:hidden\"><video src=\"clip.mp4\" width=\"200\" height=\"100\"></video></div>")]
    [InlineData("<object data=\"report.pdf\" type=\"application/pdf\" style=\"display:block;visibility:collapse\"></object>")]
    public void Pdf_does_not_report_embedded_content_a_browser_would_not_paint(string body) {
        PdfCore.PdfDocumentConversionResult result = Convert(body);

        Assert.DoesNotContain(result.Report.Warnings, item => item.Code == OfficeDiagnosticCodes.HtmlEmbeddedContentSkipped);
        Assert.False(result.HasLoss);
    }

    private static PdfCore.PdfDocumentConversionResult Convert(string body) =>
        HtmlConversionDocument.Parse("<!DOCTYPE html><html><body><p>Text</p>" + body + "</body></html>")
            .ConvertToPdfWithEvidence(new HtmlPdfExportOptions());
}
