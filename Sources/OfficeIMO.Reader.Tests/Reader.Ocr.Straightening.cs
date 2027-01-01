using OfficeIMO.Drawing;
using OfficeIMO.Ocr;
using OfficeIMO.Reader;
using OfficeIMO.Reader.Image;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>Scans that lean or lie on their side are straightened for the engine and reported in their own pixels.</summary>
public sealed class ReaderOcrStraighteningTests {
    [Theory]
    [InlineData(4D, 1)]
    [InlineData(-9D, 1)]
    // The lines show that the page lies on its side, so the engine is asked first.
    [InlineData(90D, 2)]
    [InlineData(272D, 2)]
    // An upside-down page looks like any other until the engine can't read it.
    [InlineData(180D, 3)]
    [InlineData(184D, 3)]
    public async Task AScanIsStraightenedAndItsWordsStayInPlace(double turn, int calls) {
        OfficeRasterImage scan = OcrScanFixture.Rotate(OcrScanFixture.CreatePage(), turn);
        var reader = new OcrScanFixture();

        OfficeDocumentOcrExecutionResult result = await Read(scan.ToBytes(OfficeImageExportFormat.Png)).ApplyOcrAsync(reader.Engine);

        Assert.Equal(calls, reader.Requests.Count);
        OcrResult recognized = Assert.Single(result.Recognitions).Result;
        Assert.Equal("Readable", recognized.Text);
        (double x, double y) = OcrScanFixture.FindMark(scan);
        OcrRegion word = Assert.Single(recognized.Spans).Region!;
        Assert.InRange(word.X + word.Width / 2D, x - 2D, x + 2D);
        Assert.InRange(word.Y + word.Height / 2D, y - 2D, y + 2D);
        Assert.Contains(result.Diagnostics, static item => item.Code == "ocr-image-straightened");
        Assert.Equal(reader.Requests.Sum(static request => request.Payload.LongLength), result.Report.InputBytes);
    }

    [Theory]
    [InlineData(0D, true)]
    // Engines read this as well as a straight page.
    [InlineData(0.6D, true)]
    [InlineData(5D, false)]
    public async Task AStraightScanOrACallerWithoutStraighteningSendsTheFileItself(double turn, bool straighten) {
        byte[] scan = OcrScanFixture.Rotate(OcrScanFixture.CreatePage(), turn).ToBytes(OfficeImageExportFormat.Png);
        var reader = new OcrScanFixture { ReadsEverything = true };

        OfficeDocumentOcrExecutionResult result = await Read(scan).ApplyOcrAsync(reader.Engine, new OfficeDocumentOcrExecutionOptions { StraightenScans = straighten });

        Assert.Equal(scan, Assert.Single(reader.Requests).Payload);
        Assert.DoesNotContain(result.Diagnostics, static item => item.Code == "ocr-image-straightened");
    }

    [Fact]
    public async Task AFileWithSeveralPagesIsLeftToTheEngine() {
        OfficeRasterImage page = OcrScanFixture.Rotate(OcrScanFixture.CreatePage(), 5D);
        byte[] scan = new OfficeRasterFrames(new[] { new OfficeRasterFrame(page), new OfficeRasterFrame(page) }).ToBytes(OfficeImageExportFormat.Tiff);
        var reader = new OcrScanFixture { ReadsEverything = true };

        await Read(scan, "scan.tiff").ApplyOcrAsync(reader.Engine);

        Assert.Equal(scan, Assert.Single(reader.Requests).Payload);
    }

    [Fact]
    public async Task TheOriginalIsUsedWhenTheEngineFailsOnTheStraightenedScan() {
        byte[] scan = OcrScanFixture.Rotate(OcrScanFixture.CreatePage(), 5D).ToBytes(OfficeImageExportFormat.Png);
        int calls = 0;
        var engine = new DelegateOcrEngine("fixture", (request, _) => {
            calls++;
            return Task.FromResult(request.Payload.SequenceEqual(scan) ? new OcrResult { Text = "Original", Confidence = 0.9D } : new OcrResult());
        });

        OfficeDocumentOcrExecutionResult result = await Read(scan).ApplyOcrAsync(engine);

        Assert.Equal(2, calls);
        Assert.Equal("Original", Assert.Single(result.Recognitions).Result.Text);
        Assert.DoesNotContain(result.Diagnostics, static item => item.Code == "ocr-image-straightened");
    }

    /// <summary>An engine can have its own limits, and straightening makes the picture larger.</summary>
    [Fact]
    public async Task TheOriginalIsUsedWhenTheEngineRefusesTheStraightenedScan() {
        OfficeRasterImage page = OcrScanFixture.Rotate(OcrScanFixture.CreatePage(), 5D);
        byte[] scan = page.ToBytes(OfficeImageExportFormat.Png);
        long sent = 0L;
        var engine = new DelegateOcrEngine("fixture", (request, _) => {
            sent += request.Payload.LongLength;
            return request.PixelWidth > page.Width ? throw new InvalidOperationException("The picture is too wide.")
                : Task.FromResult(new OcrResult { Text = "Original", Confidence = 0.9D });
        });

        OfficeDocumentOcrExecutionResult result = await Read(scan).ApplyOcrAsync(engine);

        Assert.Equal("Original", Assert.Single(result.Recognitions).Result.Text);
        Assert.DoesNotContain(result.Diagnostics, static item => item.Code is "ocr-engine-failed" or "ocr-image-straightened");
        Assert.Equal(sent, result.Report.InputBytes);
        Assert.True(sent > scan.Length);
    }

    /// <summary>A picture that isn't on a page has no region, so its points follow from its resolution.</summary>
    [Theory]
    [InlineData(4D)]
    [InlineData(90D)]
    public async Task WordsInPointsStayInPlace(double turn) {
        OfficeRasterImage scan = OcrScanFixture.Rotate(OcrScanFixture.CreatePage(), turn);
        var reader = new OcrScanFixture();
        var engine = new DelegateOcrEngine("fixture", async (request, token) => {
            OcrResult result = await reader.Engine.RecognizeAsync(request, token);
            OfficeImageResolution resolution = OfficeRasterImage.Load(request.Payload).Metadata!.Resolution!;
            double x = 72D / resolution.PhysicalDpiX!.Value, y = 72D / resolution.PhysicalDpiY!.Value;
            foreach (OcrTextSpan span in result.Spans) {
                span.CoordinateUnit = OcrCoordinateUnit.Points;
                span.Region = new OcrRegion { X = span.Region!.X * x, Y = span.Region.Y * y, Width = span.Region.Width * x, Height = span.Region.Height * y };
            }
            return result;
        }, reader.Engine.Capabilities);

        OfficeDocumentOcrExecutionResult result = await Read(scan.ToBytes(OfficeImageExportFormat.Png,
            new OfficeRasterEncodingOptions { Png = { DpiX = 200D, DpiY = 100D } })).ApplyOcrAsync(engine);

        (double x, double y) = OcrScanFixture.FindMark(scan);
        OcrRegion word = Assert.Single(Assert.Single(result.Recognitions).Result.Spans).Region!;
        Assert.InRange((word.X + word.Width / 2D) * 200D / 72D, x - 2D, x + 2D);
        Assert.InRange((word.Y + word.Height / 2D) * 100D / 72D, y - 2D, y + 2D);
    }

    [Theory]
    // No bytes are left to ask for the orientation.
    [InlineData(90D, true)]
    // The turned picture is too long, which shows only after the first recognition.
    [InlineData(180D, false)]
    public async Task ALimitThatKeepsAScanFromBeingTurnedIsReported(double turn, bool limitTotal) {
        byte[] scan = OcrScanFixture.Rotate(OcrScanFixture.CreatePage(), turn).ToBytes(OfficeImageExportFormat.Jpeg, new OfficeRasterEncodingOptions { Jpeg = { Quality = 40 } });
        var reader = new OcrScanFixture();
        var options = new OfficeDocumentOcrExecutionOptions();
        if (limitTotal) options.MaxTotalInputBytes = scan.Length; else options.MaxInputBytesPerCandidate = scan.Length;

        OfficeDocumentOcrExecutionResult result = await Read(scan, "scan.jpg").ApplyOcrAsync(reader.Engine, options);

        Assert.Equal("Garbled", Assert.Single(result.Recognitions).Result.Text);
        Assert.Contains(result.Diagnostics, static item => item.Code == "ocr-straightening-limit");
    }

    [Fact]
    public async Task ALimitThatKeepsTheOriginalFromBeingReadTooIsReported() {
        byte[] scan = OcrScanFixture.Rotate(OcrScanFixture.CreatePage(), 5D).ToBytes(OfficeImageExportFormat.Png);
        var sent = new List<byte[]>();
        var engine = new DelegateOcrEngine("fixture", (request, _) => {
            sent.Add(request.Payload);
            return Task.FromResult(new OcrResult());
        });
        await Read(scan).ApplyOcrAsync(engine);
        Assert.Equal(2, sent.Count);
        long straightened = sent[0].LongLength;

        OfficeDocumentOcrExecutionResult result = await Read(scan).ApplyOcrAsync(engine,
            new OfficeDocumentOcrExecutionOptions { MaxTotalInputBytes = Math.Max(straightened, scan.LongLength) });

        Assert.Equal(3, sent.Count);
        Assert.Contains(result.Diagnostics, static item => item.Code == "ocr-image-straightened");
        Assert.Contains(result.Diagnostics, static item => item.Code == "ocr-straightening-limit");
    }

    [Fact]
    public async Task ALimitThatKeepsTheOriginalFromARefusingEngineIsReportedWithTheFailure() {
        byte[] scan = OcrScanFixture.Rotate(OcrScanFixture.CreatePage(), 5D).ToBytes(OfficeImageExportFormat.Png);
        long straightened = 0L;
        var engine = new DelegateOcrEngine("fixture", (request, _) => {
            if (straightened == 0L) straightened = request.Payload.LongLength;
            throw new InvalidOperationException("The picture is too wide.");
        });
        await Read(scan).ApplyOcrAsync(engine);

        OfficeDocumentOcrExecutionResult result = await Read(scan).ApplyOcrAsync(engine,
            new OfficeDocumentOcrExecutionOptions { MaxTotalInputBytes = Math.Max(straightened, scan.LongLength) });

        Assert.Empty(result.Recognitions);
        Assert.Contains(result.Diagnostics, static item => item.Code == "ocr-engine-failed");
        Assert.Contains(result.Diagnostics, static item => item.Code == "ocr-straightening-limit");
    }

    [Fact]
    public async Task TheOriginalIsStillReadWhenTheEngineFailsOnTheTurnedScan() {
        byte[] scan = OcrScanFixture.Rotate(OcrScanFixture.CreatePage(), 5D).ToBytes(OfficeImageExportFormat.Png);
        int recognitions = 0;
        var engine = new DelegateOcrEngine("fixture", (request, _) => {
            if (request.Operation == OcrOperation.DetectOrientation)
                return Task.FromResult(new OcrResult { Orientation = new OcrOrientationResult { ClockwiseRotationDegrees = 180, Confidence = 0.8D } });
            recognitions++;
            if (request.Payload.SequenceEqual(scan)) return Task.FromResult(new OcrResult { Text = "Original", Confidence = 0.9D });
            return recognitions == 1 ? Task.FromResult(new OcrResult()) : throw new InvalidOperationException("The picture could not be read.");
        }, new OcrEngineCapabilities { SupportsOrientationDetection = true });

        OfficeDocumentOcrExecutionResult result = await Read(scan).ApplyOcrAsync(engine);

        Assert.Equal(3, recognitions);
        Assert.Equal("Original", Assert.Single(result.Recognitions).Result.Text);
    }

    [Fact]
    public async Task APictureTooLargeToBeMeasuredIsReported() {
        byte[] scan = new OfficeRasterImage(5_000, 4_100, OfficeColor.White).ToBytes(OfficeImageExportFormat.Png);
        var reader = new OcrScanFixture { ReadsEverything = true };

        OfficeDocumentOcrExecutionResult result = await Read(scan).ApplyOcrAsync(reader.Engine);

        Assert.Equal(scan, Assert.Single(reader.Requests).Payload);
        Assert.Contains(result.Diagnostics, static item => item.Code == "ocr-straightening-limit");
    }

    [Fact]
    public async Task APictureThatOnlyTheEngineCanDecodeIsSentAsItIs() {
        // No decoder for HEIC is registered here.
        byte[] photo = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Images", "Heic", "basic-8bit-srgb.heic"));
        var document = new OfficeDocumentReadResult {
            Assets = new[] { new OfficeDocumentAsset { Id = "a", Kind = "image", MediaType = "image/heic", PayloadBytes = photo } },
            OcrCandidates = new[] { new OfficeDocumentOcrCandidate { Id = "a-ocr", Kind = "image", AssetId = "a" } }
        };
        var sent = new List<byte[]>();
        var engine = new DelegateOcrEngine("fixture", (request, _) => {
            sent.Add(request.Payload);
            return Task.FromResult(new OcrResult { Text = "Readable" });
        });

        OfficeDocumentOcrExecutionResult result = await document.ApplyOcrAsync(engine);

        Assert.Equal(photo, Assert.Single(sent));
        Assert.Equal("Readable", Assert.Single(result.Recognitions).Result.Text);
    }

    [Fact]
    public async Task InputLimitsCoverTheStraightenedScan() {
        byte[] scan = OcrScanFixture.Rotate(OcrScanFixture.CreatePage(), 5D).ToBytes(OfficeImageExportFormat.Jpeg, new OfficeRasterEncodingOptions { Jpeg = { Quality = 5 } });
        var reader = new OcrScanFixture { ReadsEverything = true };

        OfficeDocumentOcrExecutionResult result = await Read(scan, "scan.jpg").ApplyOcrAsync(reader.Engine,
            new OfficeDocumentOcrExecutionOptions { MaxTotalInputBytes = scan.Length });

        Assert.Equal(scan, Assert.Single(reader.Requests).Payload);
        Assert.Contains(result.Diagnostics, static item => item.Code == "ocr-straightening-limit");
    }

    [Fact]
    public async Task CancellationDuringAnExtraCallEndsTheRecognition() {
        using var cancellation = new CancellationTokenSource();
        var engine = new DelegateOcrEngine("fixture", (_, _) => {
            cancellation.Cancel();
            return Task.FromException<OcrResult>(new OperationCanceledException());
        }, new OcrEngineCapabilities { SupportsOrientationDetection = true });

        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => Read(OcrScanFixture.Rotate(OcrScanFixture.CreatePage(), 90D).ToBytes(OfficeImageExportFormat.Png))
            .ApplyOcrAsync(engine, cancellationToken: cancellation.Token));
    }

    private static OfficeDocumentReadResult Read(byte[] scan, string name = "scan.png") =>
        new OfficeDocumentReaderBuilder().AddImageHandler(new ReaderImageOptions { IncludeAssetPayloads = true }).Build().ReadDocument(scan, name);
}
