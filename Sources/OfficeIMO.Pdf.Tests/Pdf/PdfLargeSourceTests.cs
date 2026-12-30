using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public sealed class PdfLargeSourceTests {
    [Fact]
    public void ScanAboveEightMegapixelsIsEmbeddedAtFullSize() {
        byte[] scan = OfficeRasterImageEncoder.Encode(new OfficeRasterImage(3_508, 2_600, OfficeColor.White), OfficeImageExportFormat.Tiff);

        byte[] pdf = PdfDocument.Create().Image(scan, 240, 180).ToBytes();

        PdfExtractedImage image = Assert.Single(PdfImageExtractor.ExtractImages(pdf));
        Assert.Equal((3_508, 2_600), (image.Width, image.Height));
        Assert.True(OfficeImagePdfCompatibility.TryValidate(scan, out _, out string? reason), reason);
    }

    [Fact]
    public void LongDocumentsCompareWithDefaultLimitsAndAnIgnoredFooter() {
        PdfDocument expected = Book("Original");
        PdfDocument actual = Book("Revised");
        var options = new PdfReviewComparisonOptions();
        for (int index = 0; index < 4; index++) options.Visual.IgnoredRegions.Add(new PdfPixelRegion(index * 100, 760, 100, 40));

        PdfReviewComparisonReport review = expected.Proof.CompareReview(actual, options);
        PdfVisualComparisonReport visual = PdfVisualComparer.Compare(expected.ToBytes(), actual.ToBytes());

        Assert.Equal(119, Assert.Single(review.Pages).ExpectedPageNumber);
        Assert.Equal(119, Assert.Single(visual.Pages, page => !page.IsMatch).PageNumber);
    }

    private static PdfDocument Book(string changed) {
        PdfDocument document = PdfDocument.Create(new PdfCreateOptions {
            PageSetup = { Size = new OfficePageSize(OfficeLength.Points(600), OfficeLength.Points(800)) }
        });
        for (int page = 1; page <= 120; page++) {
            if (page > 1) document.PageBreak();
            string text = page == 119 ? changed : "Page " + page;
            document.Paragraph(paragraph => paragraph.AddText(text));
        }
        return PdfDocument.Load(document.ToBytes());
    }
}
