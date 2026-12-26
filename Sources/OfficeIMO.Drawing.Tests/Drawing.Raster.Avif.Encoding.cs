using OfficeIMO.Drawing;
using Xunit;

namespace OfficeIMO.Tests;

public partial class DrawingRasterTests {
    [Theory]
    [InlineData(1, 1, false)]
    [InlineData(5, 3, true)]
    [InlineData(64, 64, false)]
    [InlineData(131, 77, true)]
    [InlineData(4200, 20, false)] // wider than one AV1 tile
    public void AvifKeepsSizeColorAndTransparency(int width, int height, bool transparent) {
        var source = new OfficeRasterImage(width, height);
        for (int y = 0; y < height; y++)
            for (int x = 0; x < width; x++)
                source.SetPixel(x, y, OfficeColor.FromRgba((byte)(40 + x % 400 / 4), (byte)(200 - y), (byte)(90 + (x + y) % 256 / 8), transparent && x < width / 2 ? (byte)60 : (byte)255));

        byte[] bytes = source.ToBytes(OfficeImageExportFormat.Avif, new OfficeRasterEncodingOptions { Avif = { Quality = 95 } });

        Assert.True(OfficeImageReader.TryIdentify(bytes, null, out OfficeImageInfo info));
        Assert.Equal((OfficeImageFormat.Avif, width, height), (info.Format, info.Width, info.Height));
        OfficeRasterImage decoded = OfficeRasterImage.Load(bytes);
        Assert.Equal((width, height), (decoded.Width, decoded.Height));
        Assert.True(AverageError(source, decoded) < 2D, $"Average error {AverageError(source, decoded)}");
        Assert.InRange(decoded.GetPixel(0, 0).A, transparent ? 55 : 255, transparent ? 65 : 255);
        Assert.InRange(decoded.GetPixel(width - 1, 0).A, 250, 255);
    }

    [Fact]
    public void AvifQualityTradesSizeForAccuracyAndGrayStaysGray() {
        var source = new OfficeRasterImage(192, 128);
        for (int y = 0; y < 128; y++)
            for (int x = 0; x < 192; x++) {
                byte value = (byte)(128 + 60 * Math.Sin(x * 0.21) + 50 * Math.Cos(y * 0.13 + x * 0.05));
                source.SetPixel(x, y, OfficeColor.FromRgb(value, value, value));
            }

        byte[] low = source.ToBytes(OfficeImageExportFormat.Avif, new OfficeRasterEncodingOptions { Avif = { Quality = 20 } });
        byte[] high = source.ToBytes(OfficeImageExportFormat.Avif, new OfficeRasterEncodingOptions { Avif = { Quality = 95 } });

        OfficeRasterImage coarse = OfficeRasterImage.Load(low), fine = OfficeRasterImage.Load(high);
        Assert.True(low.Length * 2 < high.Length, $"{low.Length} and {high.Length} bytes");
        Assert.True(AverageError(source, fine) * 2 < AverageError(source, coarse));
        for (int x = 0; x < 192; x += 7) Assert.True(fine.GetPixel(x, 64) is var pixel && pixel.R == pixel.G && pixel.G == pixel.B);
    }

    [Theory]
    [InlineData(1, OfficeImageEncodingEffort.Fast)]
    [InlineData(100, OfficeImageEncodingEffort.Balanced)]
    [InlineData(60, OfficeImageEncodingEffort.Smallest)]
    public void AvifEncodesExtremeContentThatStillDecodes(int quality, OfficeImageEncodingEffort effort) {
        var random = new Random(quality);
        var source = new OfficeRasterImage(150, 90);
        for (int y = 0; y < 90; y++)
            for (int x = 0; x < 150; x++)
                source.SetPixel(x, y, y < 45
                    ? OfficeColor.FromRgba((byte)random.Next(256), (byte)random.Next(256), (byte)random.Next(256), (byte)random.Next(256))
                    : (x + y) % 2 == 0 ? OfficeColor.White : OfficeColor.Black);

        byte[] bytes = source.ToBytes(OfficeImageExportFormat.Avif, new OfficeRasterEncodingOptions { Avif = { Quality = quality, Effort = effort } });

        OfficeRasterImage decoded = OfficeRasterImage.Load(bytes);
        Assert.Equal((150, 90), (decoded.Width, decoded.Height));
        if (quality == 100) Assert.InRange(decoded.GetPixel(60, 70).R - decoded.GetPixel(61, 70).R, 240, 255);
    }

    [Fact]
    public void AvifCarriesExifAndXmpAndLeavesOutTheColorProfile() {
        var source = new OfficeRasterImage(40, 30, OfficeColor.FromRgba(20, 120, 200, 128));
        var icc = new byte[132];
        icc[3] = 132;
        "acsp"u8.CopyTo(icc.AsSpan(36));
        var metadata = new OfficeImageMetadata { IccProfile = icc, XmpProfile = "<x:xmpmeta xmlns:x=\"adobe:ns:meta/\"/>"u8.ToArray() };
        metadata.SetExifValue(OfficeExifTag.Make, "Example Camera");

        byte[] bytes = source.ToBytes(OfficeImageExportFormat.Avif, new OfficeRasterEncodingOptions { Metadata = metadata });

        Assert.True(OfficeHeifMetadataReader.TryReadExifProfile(bytes, out OfficeImageMetadata? exif));
        Assert.Equal("Example Camera", exif!.GetExifValue(OfficeExifTag.Make)!.Value);
        Assert.True(OfficeHeifMetadataReader.TryReadXmp(bytes, out string? xmp));
        Assert.Contains("xmpmeta", xmp);
        Assert.Equal(OfficeRasterImage.Load(source.ToBytes(OfficeImageExportFormat.Avif)).GetPixels(), OfficeRasterImage.Load(bytes).GetPixels());
    }

    [Fact]
    public void AvifEncodingHonorsLimitsAndCancellation() {
        var source = new OfficeRasterImage(256, 256, OfficeColor.CornflowerBlue);
        Assert.Throws<ArgumentOutOfRangeException>(() => source.ToBytes(OfficeImageExportFormat.Avif, new OfficeRasterEncodingOptions { Avif = { Quality = 0 } }));
        Assert.Throws<OfficeLimitExceededException>(() => source.ToBytes(OfficeImageExportFormat.Avif, new OfficeRasterEncodingOptions { MaxEncodedBytes = 64 }));
        using var cancellation = new CancellationTokenSource();
        cancellation.Cancel();
        Assert.Throws<OperationCanceledException>(() => source.ToBytes(OfficeImageExportFormat.Avif, cancellationToken: cancellation.Token));
    }

    [Theory]
    [InlineData(4000, true)]
    [InlineData(9000, false)] // needs a level above 5.1
    public void AvifClaimsTheBaselineProfileOnlyWithinItsLevel(int width, bool baseline) {
        byte[] bytes = new OfficeRasterImage(width, 1, OfficeColor.White).ToBytes(OfficeImageExportFormat.Avif);

        Assert.Equal(baseline, bytes.AsSpan(0, bytes[3]).IndexOf("MA1B"u8) >= 0);
        Assert.Equal(width, OfficeRasterImage.Load(bytes).Width);
    }

    [Fact]
    public void AvifExportHasNoDensityFloor() {
        var options = new OfficeImageExportOptions { Scale = 0.0001D };

        OfficeRasterExportPlan plan = OfficeRasterExportPlanner.Resolve(10000D, 10000D, OfficeImageExportFormat.Avif, options);

        Assert.Equal(1L, plan.Limit.PixelCount);
        Assert.Throws<OfficeLimitExceededException>(() => OfficeRasterExportPlanner.Resolve(10000D, 10000D, OfficeImageExportFormat.Png, options));
    }

    private static double AverageError(OfficeRasterImage expected, OfficeRasterImage actual) {
        long total = 0;
        for (int y = 0; y < expected.Height; y++)
            for (int x = 0; x < expected.Width; x++) {
                OfficeColor a = expected.GetPixel(x, y), b = actual.GetPixel(x, y);
                total += Math.Abs(a.R - b.R) + Math.Abs(a.G - b.G) + Math.Abs(a.B - b.B);
            }
        return total / (3D * expected.Width * expected.Height);
    }
}
