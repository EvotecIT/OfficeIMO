using System.Text;
using OfficeIMO.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public partial class PdfStamperTests {
    [Fact]
    public void StampImage_AddsImageXObjectToSelectedPageAndPreservesOriginalContent() {
        byte[] source = BuildTwoPagePdf();
        byte[] image = CreateMinimalRgbPng();

        byte[] stamped = PdfStamper.StampImage(source, image, new PdfImageStampOptions {
            TargetPages = OfficePageSelector.From(2),
            X = global::OfficeIMO.OfficeLength.Points(72),
            Y = global::OfficeIMO.OfficeLength.Points(650),
            Width = global::OfficeIMO.OfficeLength.Points(24),
            Height = global::OfficeIMO.OfficeLength.Points(24)
        });

        using var pdf = PdfPigDocument.Open(new MemoryStream(stamped));
        Assert.Equal(2, pdf.NumberOfPages);

        string pdfContent = Encoding.ASCII.GetString(stamped);
        Assert.Contains("/Subtype /Image", pdfContent);
        Assert.Contains("/OIMOStampIm", pdfContent);
        Assert.Contains(" Do", pdfContent);

        string text = Normalize(PdfReadDocument.Open(stamped).ExtractText());
        Assert.Contains("Firstpagebody", text);
        Assert.Contains("Secondpagebody", text);
    }

    [Fact]
    public void StampImage_UsesInclusivePageRangeSelection() {
        byte[] source = BuildTwoPagePdf();
        byte[] image = CreateMinimalRgbPng();

        byte[] stamped = PdfStamper.StampImage(source, image, new PdfImageStampOptions {
                X = global::OfficeIMO.OfficeLength.Points(24),
                Y = global::OfficeIMO.OfficeLength.Points(24),
                Width = global::OfficeIMO.OfficeLength.Points(8),
                Height = global::OfficeIMO.OfficeLength.Points(8),
                TargetPages = OfficePageSelector.Parse("2-2")
            });

        Assert.DoesNotContain("/OIMOStampIm1 Do", string.Join("\n", GetPageContentStreams(stamped, 1)));
        Assert.Contains("/OIMOStampIm1 Do", string.Join("\n", GetPageContentStreams(stamped, 2)));
    }

    [Fact]
    public void StampImage_WithRgbaPng_PreservesSoftMaskImageObject() {
        byte[] source = BuildTwoPagePdf();

        byte[] stamped = PdfStamper.StampImage(source, CreateMinimalRgbaPng(), new PdfImageStampOptions {
            TargetPages = OfficePageSelector.From(1),
            X = global::OfficeIMO.OfficeLength.Points(72),
            Y = global::OfficeIMO.OfficeLength.Points(650),
            Width = global::OfficeIMO.OfficeLength.Points(24),
            Height = global::OfficeIMO.OfficeLength.Points(24)
        });

        string pdfContent = Encoding.ASCII.GetString(stamped);
        Assert.Contains("/Subtype /Image", pdfContent);
        Assert.Contains("/SMask", pdfContent);
        Assert.Contains("/ColorSpace /DeviceRGB", pdfContent);
        Assert.Contains("/ColorSpace /DeviceGray", pdfContent);
        Assert.Contains("/OIMOStampIm", pdfContent);
    }

    [Fact]
    public void StampImage_WithIndexedColorPngTransparency_PreservesSoftMaskImageObject() {
        byte[] source = BuildTwoPagePdf();

        byte[] stamped = PdfStamper.StampImage(source, CreateMinimalIndexedColorPng(), new PdfImageStampOptions {
            TargetPages = OfficePageSelector.From(1),
            X = global::OfficeIMO.OfficeLength.Points(72),
            Y = global::OfficeIMO.OfficeLength.Points(650),
            Width = global::OfficeIMO.OfficeLength.Points(24),
            Height = global::OfficeIMO.OfficeLength.Points(12)
        });

        string pdfContent = Encoding.ASCII.GetString(stamped);
        Assert.Contains("/Subtype /Image", pdfContent);
        Assert.Contains("/SMask", pdfContent);
        Assert.Contains("/Indexed", pdfContent);
        Assert.Contains("/ColorSpace /DeviceGray", pdfContent);
        Assert.Contains("/OIMOStampIm", pdfContent);
    }

    [Fact]
    public void StampImage_WithRgbPngTransparency_PreservesSoftMaskImageObject() {
        byte[] source = BuildTwoPagePdf();

        byte[] stamped = PdfStamper.StampImage(source, CreateMinimalRgbTransparencyPng(), new PdfImageStampOptions {
            TargetPages = OfficePageSelector.From(1),
            X = global::OfficeIMO.OfficeLength.Points(72),
            Y = global::OfficeIMO.OfficeLength.Points(650),
            Width = global::OfficeIMO.OfficeLength.Points(24),
            Height = global::OfficeIMO.OfficeLength.Points(24)
        });

        string pdfContent = Encoding.ASCII.GetString(stamped);
        Assert.Contains("/Subtype /Image", pdfContent);
        Assert.Contains("/SMask", pdfContent);
        Assert.Contains("/ColorSpace /DeviceRGB", pdfContent);
        Assert.Contains("/ColorSpace /DeviceGray", pdfContent);
        Assert.Contains("/OIMOStampIm", pdfContent);
    }

    [Fact]
    public void StampImage_WithPackedGrayscalePngTransparency_PreservesSoftMaskImageObject() {
        byte[] source = BuildTwoPagePdf();

        byte[] stamped = PdfStamper.StampImage(source, CreateMinimalPackedGrayscalePng(), new PdfImageStampOptions {
            TargetPages = OfficePageSelector.From(1),
            X = global::OfficeIMO.OfficeLength.Points(72),
            Y = global::OfficeIMO.OfficeLength.Points(650),
            Width = global::OfficeIMO.OfficeLength.Points(24),
            Height = global::OfficeIMO.OfficeLength.Points(12)
        });

        string pdfContent = Encoding.ASCII.GetString(stamped);
        Assert.Contains("/Subtype /Image", pdfContent);
        Assert.Contains("/SMask", pdfContent);
        Assert.Contains("/ColorSpace /DeviceGray", pdfContent);
        Assert.Contains("/OIMOStampIm", pdfContent);
    }
}
