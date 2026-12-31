using System.Globalization;
using System.Text;
using OfficeIMO.Drawing;
using OfficeIMO.Ocr;
using OfficeIMO.Pdf;
using OfficeIMO.Pdf.Ocr;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

/// <summary>What page recognition sends to an engine and keeps from its answer.</summary>
public sealed class PdfOcrPageReadingTests {
    /// <summary>A text layer whose codes have no characters says nothing, so it cannot stand for the words of the scan.</summary>
    [Theory]
    [InlineData("<00010002>", true)]
    // These codes equal the characters "To", but nothing in the file says so.
    [InlineData("<0054006F>", true)]
    [InlineData("(Total)", false)]
    public async Task OnlyReadableTextStandsForRecognizedWords(string layer, bool recognized) {
        string font = recognized ? "/F1" : "/F2";
        byte[] pdf = CreatePage("BT " + font + " 20 Tf 3 Tr 20 60 Td " + layer + " Tj ET");
        var engine = new DelegateOcrEngine("fixture", (_, _) => Task.FromResult(new OcrResult {
            Spans = new[] { Word("Total", 20, 20, 50, 20) }
        }));

        PdfOcrMergeResult result = await PdfDocument.Load(pdf).ReadWithOcrAsync(engine);

        Assert.Equal(recognized ? new[] { "Total" } : Array.Empty<string>(), result.Pages[0].Words.Select(static word => word.Text));
        Assert.Equal(recognized ? 0 : 1, result.Pages[0].RejectedNativeOverlapCount);
    }

    /// <summary>A scan is recognized in its own resolution within bounds, unless the caller asks for another.</summary>
    [Theory]
    [InlineData(200D, null, 400)]
    [InlineData(200D, 150D, 300)]
    [InlineData(100D, null, 300)]
    public async Task AScanIsRecognizedInItsOwnResolution(double scanDpi, double? requestedDpi, int expectedWidth) {
        // Two inches square.
        int side = (int)(scanDpi * 2D);
        byte[] scan = new OfficeRasterImage(side, side, OfficeColor.White).ToBytes(OfficeImageExportFormat.Png,
            new OfficeRasterEncodingOptions { Png = { DpiX = scanDpi, DpiY = scanDpi } });
        byte[] pdf = PdfDocument.CreateFromImages(new[] { new PdfImageDocumentSource(scan, "scan.png") }).ToBytes();
        int? width = null;
        var options = new PdfOcrMergeOptions();
        if (requestedDpi.HasValue) options.Dpi = requestedDpi.Value;

        await PdfDocument.Load(pdf).ReadWithOcrAsync(new DelegateOcrEngine("fixture", (request, _) => {
            width = request.PixelWidth;
            return Task.FromResult(new OcrResult());
        }), options);

        Assert.Equal(expectedWidth, width);
    }

    /// <summary>On a page that leans, the right end of a line is as high as the left end of the next one.</summary>
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task LinesOfALeaningPageStayApart(bool providerKnowsLines) {
        const double slope = 0.044D;
        var words = new List<OcrTextSpan>();
        var expected = new List<string>();
        for (int line = 0; line < 6; line++) {
            for (int word = 0; word < 9; word++) {
                double x = 50 + word * 55;
                string text = "l" + line.ToString(CultureInfo.InvariantCulture) + "w" + word.ToString(CultureInfo.InvariantCulture);
                expected.Add(text);
                words.Add(Word(text, x, 100 + line * 14 + x * slope, 50, 10, providerKnowsLines ? "line-" + line.ToString(CultureInfo.InvariantCulture) : null));
            }
        }
        var engine = new DelegateOcrEngine("fixture", (_, _) => Task.FromResult(new OcrResult { Spans = words }));

        PdfOcrMergeResult result = await PdfDocument.Load(CreatePage(string.Empty, 600, 400)).ReadWithOcrAsync(engine,
            new PdfOcrMergeOptions { ReconstructLayout = true });

        Assert.Equal(expected, result.Pages[0].Text.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries));
    }

    /// <summary>The space after a sentence is wider than others and stands at the same place in several lines, but is no column gap.</summary>
    [Fact]
    public async Task AWideSpaceDoesNotSplitALineOfTheProvider() {
        var words = new List<OcrTextSpan>();
        var expected = new List<string>();
        for (int line = 0; line < 4; line++) {
            var texts = new List<string>();
            for (int word = 0; word < 8; word++) {
                texts.Add("l" + line.ToString(CultureInfo.InvariantCulture) + "w" + word.ToString(CultureInfo.InvariantCulture));
                words.Add(Word(texts[word], 50 + word * 46 + (word > 3 ? 9 : 0), 100 + line * 14, 40, 7, "line-" + line.ToString(CultureInfo.InvariantCulture)));
            }
            expected.Add(string.Join(" ", texts));
        }
        var engine = new DelegateOcrEngine("fixture", (_, _) => Task.FromResult(new OcrResult { Spans = words }));

        PdfOcrMergeResult result = await PdfDocument.Load(CreatePage(string.Empty, 600, 400)).ReadWithOcrAsync(engine,
            new PdfOcrMergeOptions { ReconstructLayout = true });

        Assert.Equal(expected, result.Document.Pages[0].Analysis.Lines.Select(static line => line.Text));
    }

    /// <summary>The words of a page too dense to analyze are already recognized, so they stay in the result.</summary>
    [Theory]
    [InlineData(true, false)]
    [InlineData(false, false)]
    [InlineData(false, true)]
    public async Task APageBeyondTheAnalysisLimitKeepsItsWords(bool reconstruct, bool wholeDocument) {
        OcrTextSpan[] words = Enumerable.Range(0, 200).Select(static index =>
            Word("w" + index.ToString(CultureInfo.InvariantCulture), 20 + index % 10 * 50, 20 + index / 10 * 15, 40, 10)).ToArray();
        var engine = new DelegateOcrEngine("fixture", (_, _) => Task.FromResult(new OcrResult { Spans = words }));

        PdfOcrMergeResult result = await PdfDocument.Load(CreatePage(string.Empty, 600, 400)).ReadWithOcrAsync(engine, new PdfOcrMergeOptions {
            ReconstructLayout = reconstruct,
            ReadOptions = new PdfLoadOptions {
                Pipeline = wholeDocument
                    ? new PdfUnderstandingPipelineOptions { MaxDocumentWorkUnits = 8 }
                    : new PdfUnderstandingPipelineOptions { MaxWorkUnitsPerPage = 300 }
            }
        });

        PdfOcrPageMergeResult page = Assert.Single(result.Pages);
        Assert.Equal(200, page.Words.Count);
        Assert.Equal(words.Select(static word => word.Text!), page.Text.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries));
        Assert.Contains(page.Diagnostics, static message => message.StartsWith("ocr-layout-limit:", StringComparison.Ordinal));
    }

    /// <summary>Engines often report a box that ends a little outside the image. A box beside the page is no part of it.</summary>
    [Fact]
    public async Task AWordAcrossTheEdgeIsCutToThePage() {
        var engine = new DelegateOcrEngine("fixture", (_, _) => Task.FromResult(new OcrResult {
            Spans = new[] { Word("edge", 170, -1, 33, 12), Word("outside", 210, 20, 30, 12) }
        }));

        PdfOcrMergeResult result = await PdfDocument.Load(CreatePage(string.Empty)).ReadWithOcrAsync(engine);

        PdfRecognizedWord word = Assert.Single(result.Pages[0].Words);
        Assert.Equal("edge", word.Text);
        Assert.Equal((170D, 0D, 30D, 11D), (word.X, word.Y, Math.Round(word.Width, 6), Math.Round(word.Height, 6)));
    }

    [Fact]
    public async Task WordsLeftOutForLowConfidenceAreCounted() {
        var engine = new DelegateOcrEngine("fixture", (_, _) => {
            OcrTextSpan doubtful = Word("doubt", 20, 20, 50, 12);
            doubtful.Confidence = 0.2D;
            return Task.FromResult(new OcrResult { Spans = new[] { doubtful, Word("sure", 90, 20, 50, 12) } });
        });

        PdfOcrMergeResult result = await PdfDocument.Load(CreatePage(string.Empty)).ReadWithOcrAsync(engine);

        Assert.Equal("sure", Assert.Single(result.Pages[0].Words).Text);
        Assert.Contains(result.Pages[0].Diagnostics, static message => message.StartsWith("ocr-low-confidence: 1 ", StringComparison.Ordinal));
    }

    /// <summary>Engines read the resolution from the image, so a cleaned image keeps the one it was rendered in.</summary>
    [Fact]
    public async Task ACleanedImageKeepsItsResolutionAndReportsALeanThatStays() {
        // Text lines that lean by ten degrees.
        var lines = new OfficeRasterImage(800, 800, OfficeColor.White);
        for (int y = 160; y < 640; y += 24) for (int x = 160; x < 640; x += 40) lines.FillRectangle(x, y, 32, 8, OfficeColor.Black);
        OfficeTransform turn = OfficeTransform.Translate(-400, -400).Then(OfficeTransform.RotateDegrees(10)).Then(OfficeTransform.Translate(400, 400));
        byte[] scan = OfficeRasterResampler.Transform(lines, turn, 800, 800, OfficeColor.White, CancellationToken.None).ToBytes(OfficeImageExportFormat.Png,
            new OfficeRasterEncodingOptions { Png = { DpiX = 200, DpiY = 200 } });
        byte[] pdf = PdfDocument.CreateFromImages(new[] { new PdfImageDocumentSource(scan, "scan.png") }).ToBytes();
        double? dpi = null;
        var engine = new DelegateOcrEngine("fixture", (request, _) => {
            dpi = OfficeImageReader.Identify(request.Payload.ToArray()).DpiX;
            return Task.FromResult(new OcrResult());
        });

        PdfOcrMergeResult kept = await PdfDocument.Load(pdf).ReadWithOcrAsync(engine, new PdfOcrMergeOptions {
            ScanProcessing = new OfficeScanProcessingOptions { MaximumDeskewAngleDegrees = 5 }
        });
        Assert.InRange(dpi!.Value, 199, 201);
        Assert.Contains(kept.Pages[0].Diagnostics, static message => message.StartsWith("ocr-skew-uncorrected:", StringComparison.Ordinal));

        PdfOcrMergeResult corrected = await PdfDocument.Load(pdf).ReadWithOcrAsync(engine, new PdfOcrMergeOptions { ScanProcessing = new OfficeScanProcessingOptions() });
        Assert.InRange(corrected.Pages[0].ScanProcessing!.AppliedDeskewDegrees, -10.5D, -9.5D);
        Assert.DoesNotContain(corrected.Pages[0].Diagnostics, static message => message.StartsWith("ocr-skew-uncorrected:", StringComparison.Ordinal));
    }

    /// <summary>A camera or scanner stores the pixels as they came and records beside them how they are seen.</summary>
    [Theory]
    [InlineData(OfficeImageExportFormat.Jpeg, 6)]
    [InlineData(OfficeImageExportFormat.Jpeg, 3)]
    [InlineData(OfficeImageExportFormat.Png, 6)]
    [InlineData(OfficeImageExportFormat.Tiff, 6)]
    [InlineData(OfficeImageExportFormat.Tiff, 8)]
    [InlineData(OfficeImageExportFormat.Webp, 6)]
    public async Task ATurnedImageIsRecognizedAsItsPageShowsIt(OfficeImageExportFormat format, int orientation) {
        // The mark is at the top left of the seen picture.
        var seen = new OfficeRasterImage(80, 48, OfficeColor.White);
        seen.FillRectangle(8, 8, 16, 8, OfficeColor.Black);
        var inverse = (OfficeImageOrientation)(orientation switch { 6 => 8, 8 => 6, _ => orientation });
        var metadata = new OfficeImageMetadata();
        metadata.SetExifValue(OfficeExifTag.Orientation, (ushort)orientation);
        byte[] stored = seen.Orient(inverse).ToBytes(format, new OfficeRasterEncodingOptions { Metadata = metadata });
        (int Left, int Top, int Width) sent = default;
        var engine = new DelegateOcrEngine("fixture", (request, _) => {
            OfficeRasterImage picture = OfficeRasterImageDecoder.Decode(request.Payload, new OfficeRasterDecodeOptions { ApplyExifOrientation = false });
            sent = FindMark(picture);
            return Task.FromResult(new OcrResult { Spans = new[] { new OcrTextSpan {
                Text = "mark", Level = OcrTextSpanLevel.Word, Confidence = 1, CoordinateUnit = OcrCoordinateUnit.Pixels,
                Region = new OcrRegion { X = 8, Y = 8, Width = 16, Height = 8 }
            } } });
        });

        PdfSearchableOcrReview review = await new PdfImageDocumentSource(stored, "scan").PrepareSearchableOcrAsync(engine);

        Assert.Equal((8, 8, 80), sent);
        PdfRecognizedWord word = Assert.Single(review.Ocr.Pages[0].Words);
        OfficeRasterImage page = OfficeRasterImageDecoder.Decode(PdfPageImageRenderer.RenderPageAsPng(review.ApplyAll().Document.ToBytes()));
        double scale = page.Width / review.Ocr.Document.Pages[0].Width;
        (int left, int top, _) = FindMark(page);
        Assert.InRange(word.X * scale, left - 1.5D, left + 1.5D);
        Assert.InRange(word.Y * scale, top - 1.5D, top + 1.5D);

        static (int, int, int) FindMark(OfficeRasterImage picture) {
            int left = int.MaxValue, top = int.MaxValue;
            for (int y = 0; y < picture.Height; y++) {
                for (int x = 0; x < picture.Width; x++) {
                    if (picture.GetPixel(x, y).R >= 128) continue;
                    left = Math.Min(left, x);
                    top = Math.Min(top, y);
                }
            }
            return (left, top, picture.Width);
        }
    }

    private static OcrTextSpan Word(string text, double x, double y, double width, double height, string? line = null) => new() {
        Text = text, Level = OcrTextSpanLevel.Word, Confidence = 0.95D, CoordinateUnit = OcrCoordinateUnit.Points, LineId = line,
        Region = new OcrRegion { X = x, Y = y, Width = width, Height = height }
    };

    /// <summary>A page with a font without any mapping to characters and an ordinary one.</summary>
    private static byte[] CreatePage(string content, int width = 200, int height = 100) => Encoding.ASCII.GetBytes(
        "%PDF-1.4\n1 0 obj << /Type /Catalog /Pages 2 0 R >> endobj\n" +
        "2 0 obj << /Type /Pages /Count 1 /Kids [3 0 R] >> endobj\n" +
        "3 0 obj << /Type /Page /Parent 2 0 R /MediaBox [0 0 " + width.ToString(CultureInfo.InvariantCulture) + " " + height.ToString(CultureInfo.InvariantCulture) +
        "] /Resources << /Font << /F1 5 0 R /F2 7 0 R >> >> /Contents 4 0 R >> endobj\n" +
        "4 0 obj << /Length " + content.Length.ToString(CultureInfo.InvariantCulture) + " >> stream\n" + content + "\nendstream endobj\n" +
        "5 0 obj << /Type /Font /Subtype /Type0 /BaseFont /Unmapped /Encoding /Identity-H /DescendantFonts [6 0 R] >> endobj\n" +
        "6 0 obj << /Type /Font /Subtype /CIDFontType2 /BaseFont /Unmapped /CIDSystemInfo << /Registry (Adobe) /Ordering (Identity) /Supplement 0 >> /DW 1000 >> endobj\n" +
        "7 0 obj << /Type /Font /Subtype /Type1 /BaseFont /Helvetica >> endobj\n" +
        "trailer << /Root 1 0 R >>\n%%EOF\n");
}
