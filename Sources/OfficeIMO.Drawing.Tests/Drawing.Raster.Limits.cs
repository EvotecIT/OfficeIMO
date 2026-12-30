using OfficeIMO.Drawing;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class DrawingRasterLimitTests {
    [Fact]
    public void RasterScaleLimiterHonorsCeilingRoundedPixelLimit() {
        OfficeRasterScaleLimit limit = OfficeRasterScaleLimiter.Resolve(3D, 3D, 1D, 2L);

        Assert.True(limit.WasLimited);
        Assert.Equal(1, limit.PixelWidth);
        Assert.Equal(1, limit.PixelHeight);
        Assert.True(limit.PixelCount <= 2L);
    }

    [Fact]
    public void RasterScaleLimiterHonorsPerDimensionLimit() {
        OfficeRasterScaleLimit limit = OfficeRasterScaleLimiter.Resolve(20_000D, 100D, 1D, 10_000_000L, 16_384);

        Assert.True(limit.WasLimited);
        Assert.Equal(16_384, limit.PixelWidth);
        Assert.True(limit.PixelHeight <= 16_384);
        Assert.True(limit.PixelCount <= 10_000_000L);
    }

    [Fact]
    public void JpegPixelLimitMatchesTheSharedEncoderByteCeiling() {
        Assert.Equal(33_554_432L, OfficeRasterImageEncoder.GetMaximumPixelCount(OfficeImageExportFormat.Jpeg));
    }

    [Theory]
    [InlineData(OfficeImageExportFormat.Png, OfficeTiffCompression.PackBits)]
    [InlineData(OfficeImageExportFormat.Tiff, OfficeTiffCompression.None)]
    [InlineData(OfficeImageExportFormat.Tiff, OfficeTiffCompression.PackBits)]
    [InlineData(OfficeImageExportFormat.Tiff, OfficeTiffCompression.Lzw)]
    [InlineData(OfficeImageExportFormat.Tiff, OfficeTiffCompression.Deflate)]
    [InlineData(OfficeImageExportFormat.Tiff, OfficeTiffCompression.CcittGroup4)]
    public void ADrawingBeyondThePixelLimitsIsReducedInsteadOfRefused(OfficeImageExportFormat format, OfficeTiffCompression compression) {
        var drawing = new OfficeDrawing(800D, 100_000D);
        var options = new OfficeImageExportOptions { Format = format, MaxRasterPixels = 1_000_000_000L };
        options.RasterEncoding.Tiff.Compression = compression;

        OfficeImageExportResult result = drawing.ToImage(options);

        Assert.InRange((long)result.Width * result.Height, 1L, 50_000_000L);
        Assert.Contains(result.Diagnostics, diagnostic => diagnostic.Code == OfficeImageExportDiagnosticCodes.RasterScaleReduced);
        if (compression == OfficeTiffCompression.None) Assert.True(OfficeRasterImageDecoder.TryDecode(result.Bytes, out _));
    }

    [Fact]
    public void FallbackCodecProducesVisibleContentAndStructuredDiagnostic() {
        var diagnostics = new List<OfficeDiagnostic>();
        var codec = new OfficeRasterImageFallbackCodec(diagnostics: diagnostics, source: "sample.svg");

        Assert.True(codec.TryDecode(new byte[] { 1, 2, 3 }, "image/svg+xml", out OfficeRasterImage? image));
        Assert.NotNull(image);
        Assert.NotEqual(OfficeColor.White, image!.GetPixel(0, 0));
        OfficeDiagnostic diagnostic = Assert.Single(diagnostics);
        Assert.Equal(OfficeImageExportDiagnosticCodes.SourceImageDecodeFallback, diagnostic.Code);
        Assert.Equal("sample.svg", diagnostic.Location);
    }

    [Fact]
    public void PngDecoderRejectsOversizedHeaderBeforeInflatingImageData() {
        byte[] png = OfficePngWriter.Encode(new OfficeRasterImage(1, 1, OfficeColor.White));
        WriteBigEndian(png, 16, 100_000);
        WriteBigEndian(png, 20, 100_000);

        Assert.False(OfficePngReader.TryDecode(png, out OfficeRasterImage? image));
        Assert.Null(image);
    }

    [Fact]
    public void DrawingRendererAppliesCallerPixelCeilingBeforeManagedImageDecode() {
        byte[] png = OfficePngWriter.Encode(new OfficeRasterImage(2, 2, OfficeColor.Red));
        var drawing = new OfficeDrawing(1D, 1D);
        drawing.AddImage(
            png,
            "image/png",
            new OfficeImageProjection(new OfficeImagePlacement(0D, 0D, 1D, 1D)));

        OfficeRasterImage rendered = OfficeDrawingRasterRenderer.Render(
            drawing,
            new OfficeDrawingRasterRenderOptions {
                MaxRasterPixels = 1L,
                ImageCodec = new ThrowingCodec(new InvalidOperationException("Oversized managed images must not reach the caller codec."))
            });

        Assert.Equal(OfficeColor.Transparent, rendered.GetPixel(0, 0));
    }

    [Fact]
    public void DrawingRendererRejectsCallerCodecRasterAboveCallerPixelCeiling() {
        var drawing = new OfficeDrawing(1D, 1D);
        drawing.AddImage(
            new byte[] { 1 },
            "image/custom",
            new OfficeImageProjection(new OfficeImagePlacement(0D, 0D, 1D, 1D)));

        OfficeRasterImage rendered = OfficeDrawingRasterRenderer.Render(
            drawing,
            new OfficeDrawingRasterRenderOptions {
                ImageCodec = new OversizedCodec(),
                MaxRasterPixels = 1L
            });

        Assert.Equal(OfficeColor.Transparent, rendered.GetPixel(0, 0));
    }

    [Fact]
    public void PngDecoderRejectsOverflowingChunkLengthBeforeAllocatingItsPayload() {
        byte[] png = {
            137, 80, 78, 71, 13, 10, 26, 10,
            0x7F, 0xFF, 0xFF, 0xFF,
            (byte)'P', (byte)'L', (byte)'T', (byte)'E',
            0, 0, 0, 0
        };

        Assert.False(OfficePngReader.TryDecode(png, out OfficeRasterImage? image));
        Assert.Null(image);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void FallbackCodecHandlesMalformedAndIoFailuresFromApplicationCodecs(bool formatFailure) {
        var diagnostics = new List<OfficeDiagnostic>();
        Exception failure = formatFailure
            ? new FormatException("Malformed external image.")
            : new IOException("External image source is unavailable.");
        var codec = new OfficeRasterImageFallbackCodec(new ThrowingCodec(failure), diagnostics, "external.img");

        Assert.True(codec.TryDecode(new byte[] { 1 }, "image/custom", out OfficeRasterImage? image));
        Assert.NotNull(image);
        OfficeDiagnostic diagnostic = Assert.Single(diagnostics);
        Assert.Equal(OfficeImageExportDiagnosticCodes.SourceImageDecodeFallback, diagnostic.Code);
        Assert.Contains(failure.Message, diagnostic.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void FallbackCodecReportsSuccessfulCallerCodecUse() {
        var diagnostics = new List<OfficeDiagnostic>();
        var codec = new OfficeRasterImageFallbackCodec(new SolidCodec(), diagnostics, "external.img");

        Assert.True(codec.TryDecode(new byte[] { 1 }, "image/custom", out OfficeRasterImage? image));
        Assert.NotNull(image);
        OfficeDiagnostic diagnostic = Assert.Single(diagnostics);
        Assert.Equal(OfficeImageExportDiagnosticCodes.SourceImageDecodedByCallerCodec, diagnostic.Code);
        Assert.Equal(OfficeDiagnosticSeverity.Information, diagnostic.Severity);
        Assert.Equal("external.img", diagnostic.Location);
    }

    [Fact]
    public void FallbackCodecHandlesOverflowFromApplicationCodec() {
        var diagnostics = new List<OfficeDiagnostic>();
        var codec = new OfficeRasterImageFallbackCodec(
            new ThrowingCodec(new OverflowException("External dimensions overflowed.")),
            diagnostics,
            "external.img");

        Assert.True(codec.TryDecode(new byte[] { 1 }, "image/custom", out OfficeRasterImage? image));
        Assert.NotNull(image);
        OfficeDiagnostic diagnostic = Assert.Single(diagnostics);
        Assert.Equal(OfficeImageExportDiagnosticCodes.SourceImageDecodeFallback, diagnostic.Code);
        Assert.Contains("overflowed", diagnostic.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void RasterExportPlannerCombinesCallerAndEncoderLimitsBeforeAllocation() {
        var options = new OfficeImageExportOptions {
            Scale = 10D,
            MaxRasterPixels = 1_000L
        };

        OfficeRasterExportPlan plan = OfficeRasterExportPlanner.Resolve(
            100D,
            100D,
            OfficeImageExportFormat.Webp,
            options,
            "test surface");

        Assert.True(plan.Limit.WasLimited);
        Assert.True(plan.Limit.PixelCount <= 1_000L);
        Assert.NotNull(plan.Diagnostic);
        Assert.Equal(OfficeImageExportDiagnosticCodes.RasterScaleReduced, plan.Diagnostic!.Code);
        Assert.Equal("test surface", plan.Diagnostic.Location);
    }

    [Theory]
    [InlineData(OfficeImageExportFormat.Png)]
    [InlineData(OfficeImageExportFormat.Jpeg)]
    [InlineData(OfficeImageExportFormat.Tiff)]
    [InlineData(OfficeImageExportFormat.Webp)]
    public void RasterExportPlannerPreservesPhysicalSizeWhenReducingScale(
        OfficeImageExportFormat format) {
        var options = new OfficeImageExportOptions {
            Scale = 2D,
            MaxRasterPixels = 2_500L
        };

        OfficeRasterExportPlan plan = OfficeRasterExportPlanner.Resolve(
            100D,
            100D,
            format,
            options);
        var image = new OfficeRasterImage(
            plan.Limit.PixelWidth,
            plan.Limit.PixelHeight,
            OfficeColor.White);
        byte[] encoded = OfficeRasterImageEncoder.Encode(
            image,
            format,
            plan.CreateEncodingOptions());
        OfficeImageInfo info = OfficeImageReader.Identify(encoded);
        double expectedDpi = plan.Limit.Scale * options.UnitsPerInch;

        Assert.True(plan.Limit.WasLimited);
        Assert.InRange(info.DpiX, expectedDpi - 0.05D, expectedDpi + 0.05D);
        Assert.InRange(info.DpiY, expectedDpi - 0.05D, expectedDpi + 0.05D);
        Assert.InRange(
            image.Width / info.DpiX,
            100D / options.UnitsPerInch - 0.002D,
            100D / options.UnitsPerInch + 0.002D);
    }

    [Theory]
    [InlineData(OfficeImageExportFormat.Png, 10_000D)]
    [InlineData(OfficeImageExportFormat.Jpeg, 1_000D)]
    [InlineData(OfficeImageExportFormat.Tiff, 100_000D)]
    [InlineData(OfficeImageExportFormat.Webp, 1_000_000D)]
    public void RasterExportPlannerRejectsSafetyScaleWhoseDensityCannotBeEncoded(
        OfficeImageExportFormat format,
        double logicalSize) {
        var options = new OfficeImageExportOptions {
            MaxRasterPixels = 1L
        };

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
            OfficeRasterExportPlanner.Resolve(
                logicalSize,
                logicalSize,
                format,
                options));

        Assert.Contains(format.ToString(), exception.Message, StringComparison.Ordinal);
        Assert.Contains("minimum representable", exception.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void RasterExportPlannerRejectsFitScaleWhoseDensityCannotBeEncoded() {
        var options = new OfficeImageExportOptions {
            MaxOutputWidth = 1,
            MaxOutputHeight = 1
        };

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
            OfficeRasterExportPlanner.Resolve(
                1_000D,
                1_000D,
                OfficeImageExportFormat.Jpeg,
                options));

        Assert.Contains("Format=Jpeg", exception.Detail, StringComparison.Ordinal);
        Assert.Contains("minimum representable", exception.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void RawPixelsFollowTheRasterOverflowBehavior() {
        var drawing = new OfficeDrawing(100D, 100D);

        OfficeRasterImage reduced = drawing.ToRasterImage(new OfficeImageExportOptions { MaxRasterPixels = 100L });
        Assert.True((long)reduced.Width * reduced.Height <= 100L);

        Assert.Throws<OfficeLimitExceededException>(() => drawing.ToRasterImage(new OfficeImageExportOptions {
            MaxRasterPixels = 100L, RasterOverflowBehavior = OfficeRasterOverflowBehavior.Throw
        }));

        // A strict loss policy rejects the reduced pixels, as it rejects the reduced encoded image.
        Assert.Throws<OfficeIMO.OfficeConversionException>(() => drawing.ToRasterImage(new OfficeImageExportOptions {
            MaxRasterPixels = 100L, LossPolicy = OfficeLossPolicy.Fail
        }));
        Assert.Throws<OfficeIMO.OfficeConversionException>(() => drawing.ToImage(new OfficeImageExportOptions {
            MaxRasterPixels = 100L, LossPolicy = OfficeLossPolicy.Fail
        }));
    }

    [Fact]
    public void RasterExportPlannerCanRejectOversizedRequestsWithTypedEvidence() {
        var options = new OfficeImageExportOptions {
            Scale = 10D,
            MaxRasterPixels = 1_000L,
            RasterOverflowBehavior = OfficeRasterOverflowBehavior.Throw
        };

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
            OfficeRasterExportPlanner.Resolve(
                100D,
                100D,
                OfficeImageExportFormat.Png,
                options));

        Assert.Contains("Scale=10", exception.Detail, StringComparison.Ordinal);
        Assert.Equal(1_000_000L, exception.Actual);
        Assert.Equal(1_000L, exception.Limit);
    }

    private static void WriteBigEndian(byte[] bytes, int offset, int value) {
        bytes[offset] = (byte)(value >> 24);
        bytes[offset + 1] = (byte)(value >> 16);
        bytes[offset + 2] = (byte)(value >> 8);
        bytes[offset + 3] = (byte)value;
    }

    private sealed class ThrowingCodec : IOfficeRasterImageCodec {
        private readonly Exception _exception;

        internal ThrowingCodec(Exception exception) => _exception = exception;

        public bool TryDecode(byte[] encodedBytes, string? contentType, out OfficeRasterImage? image) {
            image = null;
            throw _exception;
        }
    }

    private sealed class SolidCodec : IOfficeRasterImageCodec {
        public bool TryDecode(byte[] encodedBytes, string? contentType, out OfficeRasterImage? image) {
            image = new OfficeRasterImage(1, 1, OfficeColor.Black);
            return true;
        }
    }

    private sealed class OversizedCodec : IOfficeRasterImageCodec {
        public bool TryDecode(byte[] encodedBytes, string? contentType, out OfficeRasterImage? image) {
            image = new OfficeRasterImage(2, 2, OfficeColor.Red);
            return true;
        }
    }
}
