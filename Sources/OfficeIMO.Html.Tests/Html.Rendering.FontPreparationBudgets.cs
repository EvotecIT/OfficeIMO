using OfficeIMO.Html;
using OfficeIMO.Html.Pdf;
using Xunit;

namespace OfficeIMO.Tests;

public sealed partial class HtmlRenderingTests {
    [Fact]
    public void HtmlPdf_DefaultFontPolicyUsesTheSharedDefaultAndCallerOverrides() {
        var options = new HtmlPdfExportOptions();
        Assert.True(options.PdfOptions.ResourcePolicy.AllowSystemFontEmbedding);
        Assert.True(options.PdfOptions.ResourcePolicy.AllowDocumentFontEmbedding);
        Assert.False(options.PdfOptions.ResourcePolicy.AllowLocalFileAccess);
        Assert.False(options.PdfOptions.ResourcePolicy.AllowRemoteResourceResolution);
        Assert.True(options.PdfOptions.ResourcePolicy.AllowDataUris);
        Assert.True(options.PdfOptions.ResourcePolicy.AllowEmbeddedPackageResources);

        options.PdfOptions.ResourcePolicy.AllowDocumentFontEmbedding = false;
        Assert.False(options.Clone().PdfOptions.ResourcePolicy.AllowDocumentFontEmbedding);
        Assert.True(new HtmlPdfExportOptions().PdfOptions.ResourcePolicy.AllowDocumentFontEmbedding);
    }

    [Fact]
    public void HtmlPdf_PageFontDiscoverySharesTheLayoutOperationLimit() {
        string html = "<style>" + string.Concat(Enumerable.Range(0, 2000)
            .Select(index => "@page p" + index + "{margin-top:60px}"))
            + "@page{@top-center{content:'ł';font:16px Arial}}body{margin:0}</style><div>Body</div>";
        HtmlConversionDocument document = HtmlConversionDocument.Parse(html);
        var options = new HtmlPdfExportOptions { MaxLayoutOperations = 10_000 };
        options.ResourcePolicy.AllowDocumentFontEmbedding = false;

        OfficeLimitExceededException error = Assert.Throws<OfficeLimitExceededException>(() =>
            HtmlPdfRenderedConverter.Convert(document, options));

        Assert.Equal(HtmlRenderDiagnosticCodes.LayoutOperationLimitExceeded, error.Code);
        Assert.Equal(nameof(HtmlRenderOptions.MaxLayoutOperations), error.LimitName);
        Assert.Contains("page-margin font", error.Message, StringComparison.Ordinal);
        options.MaxLayoutOperations = 100_000;
        Assert.Single(HtmlPdfRenderedConverter.Convert(document, options).RenderResult!.Document.Pages);
    }

    [Fact]
    public void HtmlPdf_RunningStringFontHashingSharesTheLayoutOperationLimit() {
        string family = new string('F', 5000);
        string html = "<style>@page{@top-center{content:string(h);font-family:'" + family +
            "'}}span{string-set:h 'A'}</style><div>" +
            string.Concat(Enumerable.Repeat("<span>Text</span>", 50)) + "</div>";
        HtmlConversionDocument document = HtmlConversionDocument.Parse(html);
        var options = new HtmlPdfExportOptions { MaxLayoutOperations = 100_000 };
        options.PdfOptions.ResourcePolicy.AllowDocumentFontEmbedding = false;

        OfficeLimitExceededException error = Assert.Throws<OfficeLimitExceededException>(() =>
            HtmlPdfRenderedConverter.Convert(document, options));
        Assert.Equal(HtmlRenderDiagnosticCodes.LayoutOperationLimitExceeded, error.Code);
        Assert.Contains("page-margin font family hashing", error.Message, StringComparison.Ordinal);
    }
}
