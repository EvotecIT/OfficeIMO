using OfficeIMO.Ocr;
using OfficeIMO.Pdf;
using OfficeIMO.Pdf.Ocr;
using OfficeIMO.Reader;
using OfficeIMO.Reader.Pdf;
using OfficeIMO.Tests.Pdf;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class ReaderMixedPdfOcrTests {
    [Theory]
    [InlineData(false, 180, 120, false)]
    [InlineData(true, 180, 120, true)]
    [InlineData(true, 20, 10, false)]
    [InlineData(false, 20, 10, false)]
    public void MixedPagePolicyRetainsNativeTextAndOffersSubstantialImagesForOcr(bool includeMixed, int width, int height, bool candidateExpected) {
        byte[] pdf = BuildRasterPage(width, height, includeFooter: true);
        var reader = new OfficeDocumentReaderBuilder().AddPdfHandler(new ReaderPdfOptions { IncludeMixedPageOcrCandidates = includeMixed }).Build();

        var result = reader.ReadDocument(pdf, "mixed.pdf");

        Assert.Contains(result.Blocks, block => block.Text.Contains("Footer 1", StringComparison.Ordinal));
        Assert.Equal(candidateExpected ? 1 : 0, result.OcrCandidates.Count);
        Assert.Equal(candidateExpected, result.Diagnostics.Any(diagnostic => diagnostic.Code == "ocr-needed"));
        OfficeDocumentDiagnostic[] notOffered = result.Diagnostics.Where(diagnostic => diagnostic.Code == "ocr-mixed-pages-not-offered").ToArray();
        if (includeMixed || width < 100) Assert.Empty(notOffered);
        else Assert.Equal(("1", "1"), (Assert.Single(notOffered).Attributes["pageCount"], notOffered[0].Attributes["pages"]));
        if (candidateExpected) {
            var candidate = Assert.Single(result.OcrCandidates);
            Assert.Equal(1, candidate.Location.PageNumber);
            Assert.True(candidate.TextBlockCount > 0);
            Assert.Equal(Assert.Single(result.Assets).Id, candidate.AssetId);
        }
    }

    [Theory]
    [InlineData(ReaderProjection.Full, true, true)]
    [InlineData(ReaderProjection.TextAndMetadata, true, true)]
    [InlineData(ReaderProjection.Text, true, true)]
    [InlineData(ReaderProjection.TextAndMetadata, true, false)]
    [InlineData(ReaderProjection.TextAndMetadata, false, false)]
    public void IngestionProfileReportsRasterReviewWithTheRequestedProjection(
        ReaderProjection projection, bool includeFooter, bool largeImage) {
        byte[] pdf = BuildRasterPage(largeImage ? 180 : 20, largeImage ? 120 : 10, includeFooter);
        var reader = new OfficeDocumentReaderBuilder()
            .AddPdfHandler(ReaderPdfOptions.CreateIngestionProfile()).Build();
        bool lean = projection != ReaderProjection.Full;
        var options = new ReaderOptions {
            Projection = projection,
            ResourceLimits = lean ? new ReaderResourceLimits { MaxAssets = 0 } : null
        };

        OfficeDocumentReadResult result = reader.ReadDocument(pdf, "mixed-review.pdf", options);

        if (includeFooter) Assert.Contains("Footer 1", result.GetText());
        OfficeDocumentDiagnostic[] review = result.Diagnostics.Where(item => item.Code == "ocr-needed").ToArray();
        if (largeImage || !includeFooter) {
            OfficeDocumentDiagnostic diagnostic = Assert.Single(review);
            Assert.Equal(1, diagnostic.Location!.PageNumber);
            Assert.Equal(0, diagnostic.Location.SourceBlockIndex);
        } else {
            Assert.Empty(review);
        }
        if (lean) {
            Assert.Empty(result.Assets);
            Assert.Empty(result.OcrCandidates);
        } else {
            Assert.Equal(Assert.Single(result.Assets).Id, Assert.Single(result.OcrCandidates).AssetId);
        }
    }

    [Fact]
    public void MixedPageThresholdUsesTheVisibleCropBoxInSourceCoordinates() {
        var pdf = PdfDocument.Create(new PdfCreateOptions { PageSetup = {
            Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(300), global::OfficeIMO.OfficeLength.Points(220))
        } });
        pdf.Content.Canvas(canvas => canvas
            .Image(PdfPngTestImages.CreateRgbPng(230, 230, 230), global::OfficeIMO.OfficeLength.Points(150),
                global::OfficeIMO.OfficeLength.Points(30), global::OfficeIMO.OfficeLength.Points(125),
                global::OfficeIMO.OfficeLength.Points(115))
            .Text("Footer 1", global::OfficeIMO.OfficeLength.Points(150), global::OfficeIMO.OfficeLength.Points(150),
                global::OfficeIMO.OfficeLength.Points(120), global::OfficeIMO.OfficeLength.Points(30)));
        using PdfDocument croppedDocument = PdfDocument.Load(pdf.ToBytes());
        croppedDocument.Pages.SetCropBox(120, 30, 290, 210, OfficePageSelector.From(1));
        byte[] cropped = croppedDocument.ToBytes();
        var reader = new OfficeDocumentReaderBuilder()
            .AddPdfHandler(new ReaderPdfOptions { IncludeMixedPageOcrCandidates = true }).Build();

        OfficeDocumentReadResult result = reader.ReadDocument(cropped, "cropped.pdf");

        Assert.Contains("Footer 1", result.GetText());
        var candidate = Assert.Single(result.OcrCandidates);
        Assert.Equal(Assert.Single(result.Assets).Id, candidate.AssetId);
        Assert.Equal(150, candidate.Region!.X, precision: 3);
        Assert.Equal(125, candidate.Region.Width, precision: 3);
    }

    [Theory]
    [InlineData("Invoice number 4711 total due 1200", false)]
    // A few hidden characters are not the text of the picture.
    [InlineData("4711", true)]
    public async Task AScanWhoseWordsAreInTheFileIsNotOfferedAgain(string recognized, bool offered) {
        byte[] scan = PdfDocument.Create().Image(PdfPngTestImages.CreateRgbPng(230, 230, 230), 440, 600).ToBytes();
        var engine = new DelegateOcrEngine("fixture", (_, _) => Task.FromResult(new OcrResult {
            Spans = recognized.Split(' ').Select((word, index) => new OcrTextSpan {
                Level = OcrTextSpanLevel.Word, Text = word, Confidence = 1D, CoordinateUnit = OcrCoordinateUnit.Normalized,
                Region = new OcrRegion { X = .2 + index * .1, Y = .2, Width = .09, Height = .02 }
            }).ToArray()
        }), new OcrEngineCapabilities { SupportsWordSpans = true, SupportsConfidence = true });
        byte[] searchable = (await PdfDocument.Load(scan).PrepareSearchableOcrAsync(engine)).ApplyAll().Document.ToBytes();

        foreach (bool includeMixed in new[] { true, false }) {
            OfficeDocumentReadResult result = new OfficeDocumentReaderBuilder()
                .AddPdfHandler(new ReaderPdfOptions { IncludeMixedPageOcrCandidates = includeMixed }).Build().ReadDocument(searchable, "searchable.pdf");

            Assert.Contains("4711", result.GetText());
            Assert.Equal(offered && includeMixed ? 1 : 0, result.OcrCandidates.Count);
            Assert.Equal(offered, result.Diagnostics.Any(diagnostic => diagnostic.Code is "ocr-needed" or "ocr-mixed-pages-not-offered"));
        }
    }

    [Theory]
    // Two recognized pictures with one between them that nobody recognized.
    [InlineData("100,560,400,140 100,330,400,140 100,100,400,140", "640,180", true)]
    // One page stored in strips and in tiles; not every part has words.
    [InlineData("0,528,612,264 0,264,612,264 0,0,612,264", "640", false)]
    [InlineData("0,396,306,396 306,396,306,396 0,0,306,396 306,0,306,396", "640", false)]
    // A photo of a page that is stored in layers.
    [InlineData("0,0,612,792 100,100,400,300", "640", false)]
    public void PictureWithoutRecognizedWordsIsOffered(string pictures, string lines, bool offered) {
        string content = string.Concat(pictures.Split(' ').Select(static picture => {
            string[] box = picture.Split(',');
            return "q " + box[2] + " 0 0 " + box[3] + " " + box[0] + " " + box[1] + " cm /Im0 Do Q\n";
        })) + string.Concat(lines.Split(',').Select(static y => "BT /F1 12 Tf 3 Tr 120 " + y + " Td (Invoice number 4711 total due 1200) Tj ET\n"));
        string[] objects = {
            "<< /Type /Catalog /Pages 2 0 R >>",
            "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
            "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 5 0 R /Resources << /Font << /F1 4 0 R >> /XObject << /Im0 6 0 R >> >> >>",
            "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>",
            "<< /Length " + content.Length + " >>\nstream\n" + content + "\nendstream",
            "<< /Type /XObject /Subtype /Image /Width 20 /Height 13 /ColorSpace /DeviceGray /BitsPerComponent 8 /Length 260 >>\nstream\n" + new string('A', 260) + "\nendstream"
        };
        byte[] pdf = System.Text.Encoding.ASCII.GetBytes("%PDF-1.7\n" + string.Concat(objects.Select(static (body, index) => (index + 1) + " 0 obj\n" + body + "\nendobj\n")) + "trailer\n<< /Root 1 0 R /Size 7 >>\n%%EOF");

        OfficeDocumentReadResult result = new OfficeDocumentReaderBuilder()
            .AddPdfHandler(new ReaderPdfOptions { IncludeMixedPageOcrCandidates = true, MinMixedPageImageAreaRatio = 0.1 }).Build().ReadDocument(pdf, "scans.pdf");

        Assert.Contains("4711", result.GetText());
        Assert.Equal(offered, result.OcrCandidates.Count > 0);
    }

    [Fact]
    public void MixedPagePolicyIsFrozenWhenThePdfHandlerIsRegistered() {
        var options = new ReaderPdfOptions { IncludeMixedPageOcrCandidates = true, MinMixedPageImageAreaRatio = 0 };
        var reader = new OfficeDocumentReaderBuilder().AddPdfHandler(options).Build();
        options.IncludeMixedPageOcrCandidates = false;
        var pdf = PdfDocument.Create();
        pdf.Content.Image(PdfPngTestImages.CreateRgbPng(230, 230, 230), global::OfficeIMO.OfficeLength.Points(20), global::OfficeIMO.OfficeLength.Points(10));
        pdf.Content.Paragraph(paragraph => paragraph.AddText("Native text"));
        Assert.Single(reader.ReadDocument(new MemoryStream(pdf.ToBytes()), "mixed.pdf").OcrCandidates);
    }

    private static byte[] BuildRasterPage(int width, int height, bool includeFooter) {
        var pdf = PdfDocument.Create(new PdfCreateOptions { PageSetup = {
            Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(300), global::OfficeIMO.OfficeLength.Points(220)),
            Margins = { Left = global::OfficeIMO.OfficeLength.Points(24), Right = global::OfficeIMO.OfficeLength.Points(24), Top = global::OfficeIMO.OfficeLength.Points(24), Bottom = global::OfficeIMO.OfficeLength.Points(24) }
        } });
        pdf.Content.Image(PdfPngTestImages.CreateRgbPng(230, 230, 230),
            global::OfficeIMO.OfficeLength.Points(width), global::OfficeIMO.OfficeLength.Points(height));
        if (includeFooter) pdf.Content.Paragraph(paragraph => paragraph.AddText("Footer 1"));
        return pdf.ToBytes();
    }
}
