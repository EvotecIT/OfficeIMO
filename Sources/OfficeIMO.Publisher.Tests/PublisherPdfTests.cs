using OfficeIMO.Publisher.Pdf;
using OfficeIMO.Pdf;
using OfficeIMO.Drawing;

namespace OfficeIMO.Publisher.Tests;

public sealed class PublisherPdfTests {
    [Fact]
    public void Pdf_keeps_document_pages_and_carries_source_and_rendering_evidence() {
        PublisherDocument document = PublisherDocument.Load(PublisherNativeTests.Fixture("Sample.pub"));
        OfficeConversionReport resultReport = null!;
        var result = document.ToPdf(new() { OnReport = r => resultReport = r });
        byte[] bytes = result.ToBytes();
        PdfDocument pdf = PdfDocument.Load(new System.IO.MemoryStream(bytes));
        Assert.Equal(2, pdf.Pages.Count);
        string text = pdf.ExtractText();
        Assert.Contains("This is some text", text);
        Assert.Contains("Bottom Right", text);
        Assert.Contains("second page", text);
        Assert.All(document.ReadReport.Diagnostics, source => Assert.Contains(resultReport.Diagnostics, item => item.Code == source.Code));
        Assert.True(resultReport.HasLoss);
        Assert.Throws<OfficeConversionException>(() => document.ReadReport.ThrowIfLoss());
    }

    [Fact]
    public void Pdf_save_keeps_the_caller_stream_open_and_reports_source_losses() {
        PublisherDocument document = PublisherDocument.Load(PublisherNativeTests.Fixture("Simple.pub"));
        using var output = new MemoryStream();
        OfficeConversionReport report = document.SaveAsPdf(output);
        Assert.True(output.CanWrite);
        Assert.True(output.Length > 0);
        Assert.True(report.HasLoss);
    }
    [Theory]
    [InlineData("SampleBrochure.pub", 2)]
    [InlineData("SampleNewsletter.pub", 4)]
    public void Native_metafiles_are_drawn_as_vectors_without_the_application_codec(string file, int pages) {
        var codec = new TestCodec();
        PublisherDocument document = PublisherDocument.Load(PublisherNativeTests.Fixture(file), new PublisherLoadOptions { ImageCodec = codec });
        PdfDocument pdf = PdfDocument.Load(new System.IO.MemoryStream(document.ToPdf().ToBytes()));
        Assert.Equal(pages, pdf.Pages.Count);
        Assert.Equal(0, codec.Calls);
        Assert.DoesNotContain(document.ReadReport.Diagnostics, item => item.Code == "PUB_METAFILE_RASTERIZED" ||
            item.Code == global::OfficeIMO.OfficeDiagnosticCodes.ImageSourceDecodeFallback);
        Assert.Contains(document.Pages.SelectMany(page => PublisherNativeTests.Elements(page.CreateDrawing())).OfType<OfficeDrawingImage>(),
            image => image.ContentType is "image/x-wmf" or "image/x-emf");
    }

    private sealed class TestCodec : IOfficeRasterImageCodec {
        internal int Calls { get; private set; }
        public bool TryDecode(byte[] encodedBytes, string? contentType, out OfficeRasterImage? image) {
            Calls++;
            image = new OfficeRasterImage(2, 2, OfficeColor.FromRgb(20, 160, 40));
            return true;
        }
    }
}
