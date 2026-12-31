using OfficeIMO.Drawing;
using OfficeIMO.Ocr;
using OfficeIMO.Pdf;
using OfficeIMO.Pdf.Ocr;
using OfficeIMO.Reader;
using OfficeIMO.Tests.Pdf;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class ReaderOcrPdfTests {
    [Fact]
    public async Task AdaptiveRetryEvidenceAndCoordinatesReachReaderAndPdfConsumers() {
        OcrRecognitionAttempt Attempt(string name, string text, double confidence) => new(name,
            new DelegateOcrEngine(name, (_, _) => Task.FromResult(new OcrResult {
                Text = text, Spans = new[] { new OcrTextSpan {
                    Level = OcrTextSpanLevel.Word, Text = text, Confidence = confidence,
                    CoordinateUnit = OcrCoordinateUnit.Normalized,
                    Region = new OcrRegion { X = .1, Y = .2, Width = .2, Height = .04 }
                } }
            }), new OcrEngineCapabilities { SupportsWordSpans = true, SupportsConfidence = true }));
        var engine = new AdaptiveOcrEngine("adaptive", new[] { Attempt("baseline", "Total10", .1), Attempt("retry", "Total70", 1) });
        var reader = await CreateReaderImageCandidate().ApplyOcrAsync(engine);
        OcrResult recognition = Assert.Single(reader.Recognitions).Result;
        Assert.Equal("Total70", recognition.Text);
        Assert.Contains(recognition.Diagnostics, item => item.Code == "adaptive-ocr-review-recommended");

        byte[] source = PdfDocument.Create().Image(PdfPngTestImages.CreateRgbPng(230, 230, 230), 220, 90).ToBytes();
        var review = await PdfDocument.Load(source).PrepareSearchableOcrAsync(engine);
        var page = Assert.Single(review.Ocr.Pages);
        var word = Assert.Single(page.Words);
        Assert.Equal("Total70", word.Text);
        Assert.Contains(page.ProviderDiagnostics, item => item.Code == "adaptive-ocr-review-recommended");
        Assert.Equal(review.Ocr.Document.Pages[0].Width * .1, word.X, 5);
        byte[] searchable = review.ApplyAll().Document.ToBytes();
        Assert.Equal(PdfPageImageRenderer.RenderPageAsPng(source), PdfPageImageRenderer.RenderPageAsPng(searchable));
        Assert.Contains("Total70", PdfReadDocument.Open(searchable).ExtractText());
    }

    /// <summary>A scanner often stores a sheet as it lay on the glass and lets the page turn it.</summary>
    [Theory]
    [InlineData(0, 8, 4)]
    [InlineData(90, 28, 8)]
    [InlineData(180, 56, 28)]
    [InlineData(270, 4, 56)]
    public async Task AScanOnATurnedPageIsRecognizedAsShownAndPlacedInItsOwnPixels(int rotation, int left, int top) {
        var scan = new OfficeRasterImage(80, 40, OfficeColor.White);
        scan.FillRectangle(8, 4, 16, 8, OfficeColor.Black);
        using PdfDocument pdf = PdfDocument.CreateFromImages(new[] { new PdfImageDocumentSource(scan.ToBytes(OfficeImageExportFormat.Png), "scan.png") });
        if (rotation != 0) pdf.Pages.Rotate(rotation);
        (int, int) sentAt = default;
        var engine = new DelegateOcrEngine("fixture", (request, _) => {
            OfficeRasterImage sent = OfficeRasterImageDecoder.Decode(request.Payload);
            var dark = Enumerable.Range(0, sent.Width * sent.Height).Select(index => (X: index % sent.Width, Y: index / sent.Width))
                .Where(pixel => sent.GetPixel(pixel.X, pixel.Y).R < 128).ToArray();
            sentAt = (dark.Min(static pixel => pixel.X), dark.Min(static pixel => pixel.Y));
            return Task.FromResult(new OcrResult { Text = "Block", Spans = new[] { new OcrTextSpan {
                Text = "Block", Level = OcrTextSpanLevel.Word,
                Region = new OcrRegion { X = sentAt.Item1, Y = sentAt.Item2, Width = rotation % 180 == 0 ? 16 : 8, Height = rotation % 180 == 0 ? 8 : 16 }
            } } });
        });

        OfficeDocumentOcrExecutionResult result = await OfficeIMO.Reader.Tests.ReaderTestReaders.All.ReadDocument(pdf.ToBytes(), "scan.pdf").ApplyOcrAsync(engine);

        Assert.Equal((left, top), sentAt);
        OcrRegion region = Assert.Single(Assert.Single(result.Recognitions).Result.Spans).Region!;
        Assert.Equal((8D, 4D, 16D, 8D), (region.X, region.Y, region.Width, region.Height));
    }

    [Fact]
    public async Task SharedEngineContract_IsReusableAcrossReaderAndPdfIntegrations() {
        var candidateKinds = new List<string?>();
        var engine = new DelegateOcrEngine(
            "shared-fixture",
            (request, _) => {
                candidateKinds.Add(request.CandidateKind);
                return Task.FromResult(request.CandidateKind == "page"
                    ? new OcrResult {
                        Text = "PDF scan",
                        Spans = new[] {
                            new OcrTextSpan {
                                Level = OcrTextSpanLevel.Word,
                                Text = "PDF scan",
                                Confidence = 0.95D,
                                CoordinateUnit = OcrCoordinateUnit.Normalized,
                                Region = new OcrRegion { X = 0.1D, Y = 0.2D, Width = 0.2D, Height = 0.04D }
                            }
                        }
                    }
                    : new OcrResult { Text = "Office image" });
            },
            new OcrEngineCapabilities {
                SupportedMediaTypes = new[] { "image/png" },
                SupportsWordSpans = true,
                SupportsConfidence = true,
                SupportsConcurrentRequests = true
            });

        OfficeDocumentOcrExecutionResult readerResult = await CreateReaderImageCandidate().ApplyOcrAsync(engine);
        byte[] pdf = PdfDocument.Create()
            .Image(PdfPngTestImages.CreateRgbPng(230, 230, 230), 220, 90)
            .ToBytes();
        PdfOcrMergeResult pdfResult = await PdfDocument.Load(pdf).ReadWithOcrAsync(engine);

        Assert.Equal("Office image", Assert.Single(readerResult.Recognitions).Result.Text);
        Assert.Equal("PDF scan", Assert.Single(pdfResult.Pages).Words[0].Text);
        Assert.Equal(new[] { "image", "page" }, candidateKinds);
    }

    [Fact]
    public async Task SharedRunner_SerializesOneNonConcurrentEngineAcrossReaderAndPdf() {
        var engine = new CrossIntegrationSerialOcrEngine();
        byte[] pdf = PdfDocument.Create()
            .Image(PdfPngTestImages.CreateRgbPng(230, 230, 230), 220, 90)
            .ToBytes();

        try {
            Task<OfficeDocumentOcrExecutionResult> reader = CreateReaderImageCandidate().ApplyOcrAsync(engine);
            Assert.Same(engine.FirstCallStarted, await Task.WhenAny(engine.FirstCallStarted, Task.Delay(TimeSpan.FromSeconds(10))));
            Task<PdfOcrMergeResult> pdfRead = PdfDocument.Load(pdf).ReadWithOcrAsync(engine);

            Assert.NotSame(engine.SecondCallStarted, await Task.WhenAny(engine.SecondCallStarted, Task.Delay(TimeSpan.FromMilliseconds(100))));
            engine.CompleteFirstCall();
            await Task.WhenAll(reader, pdfRead);

            Assert.Equal(1, engine.MaximumConcurrentCalls);
            Assert.Equal(2, engine.CallCount);
        } finally {
            engine.CompleteFirstCall();
        }
    }

    [Theory]
    [InlineData(OcrCoordinateUnit.Pixels)]
    [InlineData(OcrCoordinateUnit.Points)]
    [InlineData(OcrCoordinateUnit.Normalized)]
    public async Task PdfIntegration_ProjectsEveryNeutralCoordinateUnit(OcrCoordinateUnit coordinateUnit) {
        var engine = new DelegateOcrEngine(
            "geometry-fixture",
            (request, _) => Task.FromResult(new OcrResult {
                Provider = "fixture-provider",
                Model = "fixture-model",
                Language = "swe",
                Spans = new[] { CreateSpan(request, coordinateUnit) }
            }),
            new OcrEngineCapabilities {
                SupportedMediaTypes = new[] { "image/png" },
                SupportsWordSpans = true,
                SupportsConfidence = true
            });
        byte[] pdf = PdfDocument.Create()
            .Image(PdfPngTestImages.CreateRgbPng(230, 230, 230), 220, 90)
            .ToBytes();

        PdfOcrPageMergeResult page = Assert.Single((await PdfDocument.Load(pdf).ReadWithOcrAsync(engine)).Pages);
        PdfRecognizedWord word = Assert.Single(page.Words);

        Assert.Equal(20D, word.X, 3);
        Assert.Equal(30D, word.Y, 3);
        Assert.Equal(40D, word.Width, 3);
        Assert.Equal(10D, word.Height, 3);
        Assert.Equal("fixture-provider", page.Provider);
        Assert.Equal("fixture-model", page.Model);
        Assert.Equal("swe", page.Language);
    }

    private static OcrTextSpan CreateSpan(OcrRequest request, OcrCoordinateUnit unit) {
        OcrRegion page = request.Region ?? throw new InvalidOperationException("PDF page geometry is required.");
        double scaleX = request.PixelWidth.GetValueOrDefault() / page.Width;
        double scaleY = request.PixelHeight.GetValueOrDefault() / page.Height;
        OcrRegion region = unit switch {
            OcrCoordinateUnit.Pixels => new OcrRegion { X = 20D * scaleX, Y = 30D * scaleY, Width = 40D * scaleX, Height = 10D * scaleY },
            OcrCoordinateUnit.Points => new OcrRegion { X = 20D, Y = 30D, Width = 40D, Height = 10D },
            OcrCoordinateUnit.Normalized => new OcrRegion { X = 20D / page.Width, Y = 30D / page.Height, Width = 40D / page.Width, Height = 10D / page.Height },
            _ => throw new ArgumentOutOfRangeException(nameof(unit))
        };
        return new OcrTextSpan {
            Level = OcrTextSpanLevel.Word,
            Text = "Invoice",
            Confidence = 0.92D,
            BlockId = "block-2",
            ParagraphId = "paragraph-3",
            LineId = "line-4",
            Region = region,
            CoordinateUnit = unit
        };
    }

    private static OfficeDocumentReadResult CreateReaderImageCandidate() {
        byte[] payload = { 1, 2, 3 };
        var location = new ReaderLocation { Path = "workbook.xlsx", PageNumber = 1, SourceBlockKind = "image", BlockAnchor = "asset-1" };
        var candidate = new OfficeDocumentOcrCandidate {
            Id = "ocr-1",
            Kind = "image",
            AssetId = "asset-1",
            Location = location,
            Region = new OfficeDocumentRegion { X = 0D, Y = 0D, Width = 10D, Height = 10D }
        };
        return new OfficeDocumentReadResult {
            Kind = ReaderInputKind.Excel,
            Source = new OfficeDocumentSource { Path = "workbook.xlsx", SourceId = "workbook-1" },
            Assets = new[] {
                new OfficeDocumentAsset {
                    Id = "asset-1",
                    Kind = "image",
                    MediaType = "image/png",
                    Extension = ".png",
                    Length = payload.LongLength,
                    PayloadBytes = payload,
                    PayloadHash = OfficeDocumentAssetHash.ComputeSha256Hex(payload),
                    Location = location
                }
            },
            OcrCandidates = new[] { candidate },
            Pages = new[] { new OfficeDocumentPage { Number = 1, Location = location, OcrCandidates = new[] { candidate } } }
        };
    }

    private sealed class CrossIntegrationSerialOcrEngine : IOcrEngine {
        private readonly TaskCompletionSource<object?> _completeFirstCall =
            new TaskCompletionSource<object?>(TaskCreationOptions.RunContinuationsAsynchronously);
        private readonly TaskCompletionSource<object?> _firstCallStarted =
            new TaskCompletionSource<object?>(TaskCreationOptions.RunContinuationsAsynchronously);
        private readonly TaskCompletionSource<object?> _secondCallStarted =
            new TaskCompletionSource<object?>(TaskCreationOptions.RunContinuationsAsynchronously);
        private int _activeCalls;
        private int _callCount;
        private int _maximumConcurrentCalls;

        public string Id => "cross-integration-serial";

        public OcrEngineCapabilities Capabilities { get; } = new OcrEngineCapabilities {
            SupportedMediaTypes = new[] { "image/png" },
            SupportsWordSpans = true,
            SupportsConcurrentRequests = false
        };

        internal Task FirstCallStarted => _firstCallStarted.Task;
        internal Task SecondCallStarted => _secondCallStarted.Task;
        internal int CallCount => Volatile.Read(ref _callCount);
        internal int MaximumConcurrentCalls => Volatile.Read(ref _maximumConcurrentCalls);

        public async Task<OcrResult> RecognizeAsync(OcrRequest request, CancellationToken cancellationToken = default) {
            int call = Interlocked.Increment(ref _callCount);
            int active = Interlocked.Increment(ref _activeCalls);
            UpdateMaximum(active);
            if (call == 1) _firstCallStarted.TrySetResult(null);
            if (call == 2) _secondCallStarted.TrySetResult(null);
            try {
                if (call == 1) await _completeFirstCall.Task.ConfigureAwait(false);
                if (request.CandidateKind == "page") {
                    return new OcrResult {
                        Text = "PDF scan",
                        Spans = new[] {
                            new OcrTextSpan {
                                Level = OcrTextSpanLevel.Word,
                                Text = "PDF scan",
                                Confidence = 0.95D,
                                CoordinateUnit = OcrCoordinateUnit.Points,
                                Region = new OcrRegion { X = 20D, Y = 30D, Width = 40D, Height = 10D }
                            }
                        }
                    };
                }
                return new OcrResult { Text = "Office image" };
            } finally {
                Interlocked.Decrement(ref _activeCalls);
            }
        }

        internal void CompleteFirstCall() {
            _completeFirstCall.TrySetResult(null);
        }

        private void UpdateMaximum(int active) {
            while (true) {
                int current = Volatile.Read(ref _maximumConcurrentCalls);
                if (active <= current || Interlocked.CompareExchange(ref _maximumConcurrentCalls, active, current) == current) return;
            }
        }
    }
}
