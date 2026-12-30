using OfficeIMO.DjVu.Pdf;
using OfficeIMO.Ocr;
using OfficeIMO.Pdf;

namespace OfficeIMO.DjVu.Tests;

public sealed class PdfConversionTests {
    [Fact]
    public void UnsetTotalsGrowWithTheSelectedPagesAndSetOnesStay() {
        var book = new DjVuPdfExportOptions { SelectedPageCount = 200 };
        Assert.Equal(800L * 1024 * 1024, book.MaxTotalImageBytes);
        Assert.Equal(1_000_000, book.MaxTextSpans);

        var limited = new DjVuPdfExportOptions { MaxTotalImageBytes = DjVuPdfExportOptions.DefaultMaxTotalImageBytes, MaxTextSpans = 10 }.Clone();
        limited.SelectedPageCount = 200;
        Assert.Equal(DjVuPdfExportOptions.DefaultMaxTotalImageBytes, limited.MaxTotalImageBytes);
        Assert.Equal(10, limited.MaxTextSpans);
    }
    [Fact]
    public void StoredUnicodeIsSearchableWithPhysicalRotatedPageSize() {
        var document = DjVuDocument.Load(ReaderAdapterTests.Fixture("unicode.djvu"));
        OfficeConversionReport report = null!;
        using (PdfDocument converted = document.ToPdf(new DjVuPdfExportOptions { OnReport = r => report = r })) {
            Assert.DoesNotContain(report.Diagnostics, d => d.Code == "djvu.pdf.ocr-text");
            var pdf = PdfDocument.Load(new System.IO.MemoryStream(converted.ToBytes()));
            Assert.Contains("Zażółć 😀", pdf.ExtractText());
            var page = Assert.Single(pdf.Inspect().Pages);
            Assert.Equal(96 * 72.0 / 300, page.Width, 2);
            Assert.Equal(128 * 72.0 / 300, page.Height, 2);
        }
        using var output = new MemoryStream(new byte[100_000], true);
        document.SaveAsPdf(output);
        Assert.True(output.CanWrite);
        Assert.Equal(0, output.Position);
        Assert.True(output.Length < 100_000);
        Assert.Contains("Zażółć", PdfDocument.Load(new System.IO.MemoryStream(output.ToArray())).ExtractText());
    }

    [Fact]
    public async Task ExplicitOcrRunsOnlyForSelectedAbsentAndEmptyTextAndPreservesProvenance() {
        var document = DjVuDocument.Load(ReaderAdapterTests.Fixture("reader-book.djvu"));
        var calls = new System.Collections.Generic.List<int>();
        var engine = new DelegateOcrEngine("fixture-engine", (request, token) => {
            calls.Add(request.PageNumber!.Value);
            Assert.Equal("image/png", request.MediaType);
            Assert.True(request.Payload.Length > 8);
            return Task.FromResult(new OcrResult { Text = "Recognized " + request.PageNumber,
                Provider = "fixture-provider", Model = "fixture-v1", Confidence = .99,
                Spans = new[] { new OcrTextSpan { Sequence = 0, Text = "Recognized " + request.PageNumber, Level = OcrTextSpanLevel.Word,
                    CoordinateUnit = OcrCoordinateUnit.Normalized, Region = new OcrRegion { X = .1, Y = .2, Width = .6, Height = .15 }, Confidence = .99 } } });
        }, new OcrEngineCapabilities { SupportsWordSpans = true });
        var (converted, report) = await document.ToPdfAsync(new DjVuPdfExportOptions { OcrEngine = engine, PageSelector = OfficePageSelector.From(4, 2, 3, 1) });
        using (converted) {
            Assert.Equal(new[] { 3, 1 }, calls);
            Assert.Equal(new[] { "page 3", "page 1" }, report.Diagnostics.Where(d => d.Code == "djvu.pdf.ocr-text").Select(d => d.Location));
            Assert.Contains(report.Diagnostics, d => d.Code == "djvu.pdf.stored-text-corrupt");
            var pdf = PdfDocument.Load(new System.IO.MemoryStream(converted.ToBytes()));
            Assert.Equal(4, pdf.Pages.Count);
            // Output pages follow the requested order 4, 2, 3, 1: none, stored text, OCR, OCR.
            Assert.Equal(string.Empty, pdf.Pages[0].ExtractText().Trim());
            Assert.Contains("Zażółć 😀", pdf.Pages[1].ExtractText());
            Assert.Contains("Recognized 3", pdf.Pages[2].ExtractText());
            Assert.Contains("Recognized 1", pdf.Pages[3].ExtractText());
        }
        calls.Clear();
        await document.ToPdfAsync(new DjVuPdfExportOptions { OcrEngine = engine, PageSelector = OfficePageSelector.From(2, 4) });
        Assert.Empty(calls);
        Assert.Throws<InvalidOperationException>(() => document.ToPdf(new DjVuPdfExportOptions { OcrEngine = engine }, out _));
    }

    [Fact]
    public async Task GeometryFreeOcrAndInvalidOutputCannotProduceInventedSearchLocations() {
        var document = DjVuDocument.Load(ReaderAdapterTests.Fixture("palette.djvu"));
        int calls = 0;
        var engine = new DelegateOcrEngine("fixture", (request, token) => { calls++; return Task.FromResult(new OcrResult { Text = "No geometry" }); });
        var settings = new DjVuPdfExportOptions { OcrEngine = engine };
        using var readOnly = new MemoryStream(Array.Empty<byte>(), false);
        await Assert.ThrowsAsync<ArgumentException>(() => document.SaveAsPdfAsync(readOnly, settings));
        await Assert.ThrowsAsync<ArgumentException>(() => document.SaveAsPdfAsync(" ", settings));
        Assert.Equal(0, calls);
        var (converted, report) = await document.ToPdfAsync(settings);
        using (converted) {
            Assert.DoesNotContain(report.Diagnostics, d => d.Code == "djvu.pdf.ocr-text");
            Assert.Contains(report.Diagnostics, d => d.Code == "djvu.pdf.ocr-geometry-missing");
            Assert.Equal(string.Empty, PdfDocument.Load(new System.IO.MemoryStream(converted.ToBytes())).ExtractText().Trim());
        }
    }

    [Fact]
    public void PageTextImageAndSerializationLimitsAndCancellationStayExplicit() {
        var document = DjVuDocument.Load(ReaderAdapterTests.Fixture("reader-book.djvu"));
        Assert.Throws<OfficeLimitExceededException>(() => document.ToPdf(new DjVuPdfExportOptions { PdfOptions = new OfficeIMO.Pdf.PdfCreateOptions { MaxGeneratedPages = 1 } }, out _));
        Assert.Throws<OfficeLimitExceededException>(() => document.ToPdf(new DjVuPdfExportOptions { PageSelector = OfficePageSelector.From(2), MaxTextCharacters = 1 }, out _));
        Assert.Throws<ArgumentException>(() => document.ToPdf(new DjVuPdfExportOptions { PageSelector = OfficePageSelector.From(2, 2) }, out _));
        Assert.Throws<OperationCanceledException>(() => document.ToPdf(null, new CancellationToken(true)).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
        Assert.Equal("MaxOutputBytes", Assert.IsType<OfficeLimitExceededException>(Assert.Throws<OfficeConversionException>(() => document.ToPdf(new DjVuPdfExportOptions { PageSelector = OfficePageSelector.From(2), MaxOutputBytes = 128 })).InnerException).LimitName);
        Assert.Throws<OfficeLimitExceededException>(() => document.ToPdf(new DjVuPdfExportOptions { MaxTotalImageBytes = 32 }, out _));
        Assert.Throws<ArgumentException>(() => document.ToPdf(new DjVuPdfExportOptions {
            PdfOptions = new PdfCreateOptions { MaxGeneratedOutputBytes = 1024 }
        }, out _));
    }

    [Fact]
    public void PathSaveHonoursFileConflictAndLeavesTheCallerOptionsUnchanged() {
        var document = DjVuDocument.Load(ReaderAdapterTests.Fixture("reader-book.djvu"));
        string path = Path.Combine(Path.GetTempPath(), "officeimo-djvu-" + Guid.NewGuid().ToString("N") + ".pdf");
        byte[] existing = { 1, 2, 3 };
        File.WriteAllBytes(path, existing);
        try {
            var options = new DjVuPdfExportOptions { PageSelector = OfficePageSelector.From(1), FileConflict = OfficeFileConflictPolicy.Fail };
            Assert.IsType<IOException>(Assert.Throws<OfficeConversionException>(() => document.SaveAsPdf(path, options)).InnerException);
            Assert.Equal(existing, File.ReadAllBytes(path));
            Assert.Null(options.PdfOptions.MaxGeneratedOutputBytes);

            options.FileConflict = OfficeFileConflictPolicy.Replace;
            document.SaveAsPdf(path, options);
            Assert.Single(PdfDocument.Load(File.ReadAllBytes(path)).Pages);
        } finally {
            File.Delete(path);
        }
    }
}
