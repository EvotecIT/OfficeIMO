using OfficeIMO.Drawing;
using OfficeIMO.Html;
using OfficeIMO.Html.Pdf;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests;

public sealed partial class HtmlRenderingTests {
    private const string PagedImageHtml = "<style>@page{size:160px 120px;margin:10px;"
        + "@bottom-center{content:'Page ' counter(page) ' of ' counter(pages)}}"
        + "body{margin:0;font:12px Arial}p{margin:0}</style><p>First page</p>"
        + "<p style='break-before:page'>Second page</p>";

    [Theory]
    [InlineData(OfficeImageExportFormat.Png)]
    [InlineData(OfficeImageExportFormat.Jpeg)]
    [InlineData(OfficeImageExportFormat.Svg)]
    public void HtmlImages_DefaultPagesAreIdenticalToPdfPages(OfficeImageExportFormat format) {
        var document = HtmlConversionDocument.Parse(PagedImageHtml);
        var options = new HtmlRenderOptions { AllowSystemFontFallback = false };
        var actual = document.ToImages(options.WithFormat(format));
        var expected = document.ConvertToPdfWithEvidence(new HtmlPdfExportOptions(options)).ToImages(
            new PdfImageExportOptions { Format = format });

        Assert.Equal(2, actual.Count);
        Assert.Equal(expected.Count, actual.Count);
        for (int index = 0; index < actual.Count; index++) {
            Assert.Equal(160, actual[index].Width);
            Assert.Equal(120, actual[index].Height);
            Assert.Equal(expected[index].Bytes, actual[index].Bytes);
        }
    }

    [Theory]
    [InlineData(96D, 160, 120)]
    [InlineData(144D, 240, 180)]
    public async Task HtmlImages_SelectionAndAsyncStreamingUseTheSamePdfScene(double dpi, int width, int height) {
        var document = HtmlConversionDocument.Parse(PagedImageHtml + "<p style='break-before:page'>Third page</p>");
        var options = new HtmlRenderOptions { AllowSystemFontFallback = false, Scale = dpi / HtmlRenderOptions.CssPixelsPerInch };
        var all = document.ToImages(options.WithFormat(OfficeImageExportFormat.Png));
        var pdfPages = document.ConvertToPdfWithEvidence(new HtmlPdfExportOptions(options)).ToImages(
            new PdfImageExportOptions { Format = OfficeImageExportFormat.Png, Scale = dpi / 96D });
        Assert.Equal(all.Count, pdfPages.Count);
        for (int index = 0; index < all.Count; index++) Assert.Equal(pdfPages[index].Bytes, all[index].Bytes);
        var streamed = new List<OfficeImageExportResult>();
        await document.RenderImagesAsync(OfficeImageExportFormat.Png, async (image, token) => {
            await Task.Yield();
            token.ThrowIfCancellationRequested();
            streamed.Add(image);
        }, options);
        var retained = HtmlRenderEngine.Execute(document, HtmlRenderRequest.Create(HtmlRenderIntentProfile.PrintPaged,
            HtmlRenderEncoder.Png, HtmlPdfExportOptions.ForImageExport(options)).WithPageSet(HtmlRenderPageSet.Page(1)));
        var selected = retained.ToImage();
        Assert.Equal(width, selected.Width);
        Assert.Equal(height, selected.Height);
        Assert.Equal("Page 2", selected.Name);
        Assert.Equal(all[1].Bytes, selected.Bytes);
        Assert.Equal(all.Count, streamed.Count);
        for (int index = 0; index < all.Count; index++) Assert.Equal(all[index].Bytes, streamed[index].Bytes);

        options.PageSelector = OfficePageSelector.Parse("3,1");
        options.MaxOutputs = 2;
        HtmlRenderOptions selectedOptions = options.Clone();
        options.PageSelector = OfficePageSelector.Parse("2");
        var ordered = document.ToImages(selectedOptions.WithFormat(OfficeImageExportFormat.Png));
        Assert.Equal(new[] { "Page 3", "Page 1" }, ordered.Select(image => image.Name));
        Assert.Equal(all[2].Bytes, ordered[0].Bytes);
        Assert.Equal(all[0].Bytes, ordered[1].Bytes);
        Assert.Equal(new int?[] { 0, 1 }, ordered.Select(image => image.SequenceIndex));
        Assert.All(ordered, image => Assert.Equal(2, image.SequenceCount));
        streamed.Clear();
        await document.RenderImagesAsync(OfficeImageExportFormat.Png, (image, _) => {
            streamed.Add(image);
            return Task.CompletedTask;
        }, selectedOptions);
        Assert.Equal(ordered.Select(image => image.Name), streamed.Select(image => image.Name));
        for (int index = 0; index < ordered.Count; index++) Assert.Equal(ordered[index].Bytes, streamed[index].Bytes);
        var secondPage = selectedOptions.WithFormat(OfficeImageExportFormat.Png);
        secondPage.PageSelector = OfficePageSelector.Parse("2");
        Assert.Equal(all[1].Bytes, document.ToImage(secondPage).Bytes);
        Assert.Equal(all[1].Bytes, (await document.ToImageAsync(secondPage)).Bytes);
        Assert.Throws<ArgumentException>(() => document.ToImage(selectedOptions.WithFormat(OfficeImageExportFormat.Png)));
        var selectedRetained = HtmlRenderEngine.Execute(document, HtmlRenderRequest.Create(HtmlRenderIntentProfile.PrintPaged,
            HtmlRenderEncoder.Png, HtmlPdfExportOptions.ForImageExport(selectedOptions)).WithPageSet(HtmlRenderPageSet.Page(1)));
        Assert.Equal(all[1].Bytes, selectedRetained.ToImage().Bytes);
        selectedOptions.PageSelector = OfficePageSelector.Parse("3,1,3");
        streamed.Clear();
        Assert.Throws<OfficeImageExportBatchLimitException>(() => document.RenderImages(
            OfficeImageExportFormat.Png, streamed.Add, selectedOptions));
        await Assert.ThrowsAsync<OfficeImageExportBatchLimitException>(() => document.RenderImagesAsync(
            OfficeImageExportFormat.Png, (image, _) => { streamed.Add(image); return Task.CompletedTask; }, selectedOptions));
        Assert.Empty(streamed);
    }

    [Fact]
    public void HtmlImages_ExplicitScreenFullPageRemainsAContinuousScreenshot() {
        var document = HtmlConversionDocument.Parse(PagedImageHtml);
        var request = HtmlRenderRequest.Create(HtmlRenderIntentProfile.ScreenFullPage,
            HtmlRenderEncoder.Png, HtmlPdfExportOptions.ForImageExport(new HtmlRenderOptions {
                ViewportWidth = 240D, Margins = HtmlRenderMargins.All(0D), AllowSystemFontFallback = false
            }));
        var actual = Assert.Single(document.ToImages(request));
        var continuous = request.Options;
        continuous.Mode = HtmlRenderMode.Continuous;
        var expected = Assert.Single(document.ToImages(continuous.WithFormat(OfficeImageExportFormat.Png)));
        Assert.Equal(240, actual.Width);
        Assert.True(actual.Height < 120);
        Assert.Equal(expected.Bytes, actual.Bytes);
    }
}
