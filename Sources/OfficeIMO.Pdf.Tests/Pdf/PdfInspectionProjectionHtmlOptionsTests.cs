using OfficeIMO.Html.Pdf;
using OfficeIMO.Pdf;
using OfficeIMO.TestAssets;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public sealed class PdfInspectionProjectionHtmlOptionsTests {
    [Theory]
    [InlineData(false, false)]
    [InlineData(false, true)]
    [InlineData(true, false)]
    [InlineData(true, true)]
    public void OpenedHtmlExportPreservesSkippedProjectionThroughPageSelection(bool skipImages, bool usePageRanges) {
        PdfDocument pdf = PdfDocument.Load(PdfInspectionProjectionFixture.Build(skipImages ? 32 : 1),
            skipImages ? new PdfLoadOptions { Limits = new PdfReadLimits { MaxContentOperands = 20 } } : null);
        var options = new PdfHtmlExportOptions {
            ReadOptions = new PdfLoadOptions { IncludeImages = !skipImages, IncludeFormWidgets = skipImages,
                PageSelector = OfficePageSelector.From(1) },
            PageSelector = usePageRanges ? OfficePageSelector.FromRange(1, 1) : null
        };
        InvalidOperationException error = Assert.Throws<InvalidOperationException>(() => pdf.ToHtmlResult(options));
        Assert.Contains("unrequested projection", error.Message);
    }

    [Fact]
    public void OpenedHtmlExportPreservesBothSkippedProjectionsBeforeOptionalImageBudget() {
        PdfDocument pdf = PdfDocument.Load(PdfInspectionProjectionFixture.Build(32),
            new PdfLoadOptions { Limits = new PdfReadLimits { MaxContentOperands = 20 } });
        Assert.Throws<OfficeLimitExceededException>(() => pdf.ToHtmlResult());
        var options = new PdfHtmlExportOptions {
            ReadOptions = new PdfLoadOptions { IncludeImages = false, IncludeFormWidgets = false },
            PageSelector = OfficePageSelector.FromRange(1, 1)
        };
        InvalidOperationException error = Assert.Throws<InvalidOperationException>(() => pdf.ToHtmlResult(options));
        Assert.Contains("unrequested projection", error.Message);
    }

    [Fact]
    public void OpenedHtmlExportFullDefaultRetainsSelectedImagesAndWidgets() {
        PdfDocument pdf = PdfDocument.Load(PdfInspectionProjectionFixture.Build());
        PdfHtmlConversionResult result = pdf.ToHtmlResult(new PdfHtmlExportOptions {
            PageSelector = OfficePageSelector.FromRange(1, 1)
        });
        Assert.Contains("Native page text", result.Value);
        Assert.Equal(new[] { 1 }, result.Summary.PageNumbers);
        Assert.Equal(1, result.Summary.ImageCount);
        Assert.Equal(1, result.Summary.FormWidgetCount);
    }
}
