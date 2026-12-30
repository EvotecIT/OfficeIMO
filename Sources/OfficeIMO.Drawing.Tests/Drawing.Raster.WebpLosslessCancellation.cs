using OfficeIMO.Drawing;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class DrawingWebpLosslessCancellationTests {
    [Theory]
    [InlineData(false, false)]
    [InlineData(false, true)]
    [InlineData(true, false)]
    [InlineData(true, true)]
    public void ByteArrayOverloadsPreserveCompressionAndEveryRgbaSample(bool density, bool transparency) {
        OfficeRasterImage image = CreateRepeatedImage(transparency);
        byte[] original = image.GetPixels();
        var options = new OfficeWebpEncodeOptions {
            WritePhysicalResolution = density, DpiX = 144, DpiY = 120
        };
        byte[] expected = density ? OfficeWebpCodec.Encode(image, 144, 120) : OfficeWebpCodec.Encode(image);
        using var cancellation = new CancellationTokenSource();

        Assert.Equal(expected, OfficeWebpCodec.Encode(image, options));
        Assert.Equal(expected, OfficeWebpCodec.Encode(image, options, CancellationToken.None));
        Assert.Equal(expected, OfficeWebpCodec.Encode(image, options, cancellation.Token));
        Assert.True(expected.Length < original.Length / 4);
        Assert.True(OfficeWebpCodec.TryDecode(expected, out OfficeRasterImage? decoded));
        Assert.Equal(original, decoded!.GetPixels());
        Assert.Equal(original, image.GetPixels());
        if (density) {
            OfficeImageInfo info = OfficeImageReader.Identify(expected);
            Assert.Equal(144D, info.DpiX, 6);
            Assert.Equal(120D, info.DpiY, 6);
        }
    }

    [Fact]
    public void CancelledByteArrayEncodingPreservesTheSource() {
        OfficeRasterImage image = CreateRepeatedImage(transparency: true);
        byte[] original = image.GetPixels();
        using var cancellation = new CancellationTokenSource();
        cancellation.Cancel();

        Assert.Throws<OperationCanceledException>(() =>
            OfficeWebpCodec.Encode(image, new OfficeWebpEncodeOptions(), cancellation.Token));
        Assert.Equal(original, image.GetPixels());
        Assert.True(OfficeWebpCodec.TryDecode(OfficeWebpCodec.Encode(image), out OfficeRasterImage? decoded));
        Assert.Equal(original, decoded!.GetPixels());
    }

    [Fact]
    public void ByteArrayWorkingSetIncludesCallerBuffersBeforeAllocatingCompressionScratch() {
        var image = new OfficeRasterImage(1, 1, OfficeColor.White);
        var options = new OfficeWebpEncodeOptions { RetainedManagedBytes = OfficeRasterGuards.MaxDecodedBytes };

        Assert.Throws<ArgumentException>(() => OfficeWebpCodec.Encode(image, options));
        Assert.Throws<ArgumentException>(() => OfficeWebpCodec.Encode(image, options, CancellationToken.None));
    }

    [Fact]
    public void OptionalCompressionFallsBackToLiteralWhenOnlyTheLiteralWorkingSetFits() {
        var image = new OfficeRasterImage(1, 1, OfficeColor.White);
        var options = new OfficeWebpEncodeOptions {
            RetainedManagedBytes = OfficeRasterGuards.MaxDecodedBytes - 64L * 1024L
        };
        byte[] original = image.GetPixels();
        byte[] compressed = OfficeWebpCodec.Encode(image);
        using var stream = new MemoryStream();
        OfficeWebpCodec.EncodeTo(image, stream, options);
        byte[] expected = stream.ToArray();

        Assert.True(expected.Length > compressed.Length);
        Assert.True(OfficeWebpCodec.IsEncodingWorkingSetWithinLimit(
            rgbaBytes: original.LongLength,
            outputBytes: expected.LongLength,
            compressedCandidateBytes: 0L,
            metadataBytes: 0L,
            additionalRetainedManagedBytes: options.RetainedManagedBytes));
        Assert.Equal(expected, OfficeWebpCodec.Encode(image, options));
        Assert.Equal(expected, OfficeWebpCodec.Encode(image, options, CancellationToken.None));
        Assert.True(OfficeWebpCodec.TryDecode(expected, out OfficeRasterImage? decoded));
        Assert.Equal(original, decoded!.GetPixels());
    }

    [Theory]
    [InlineData(OfficeImageEncodingEffort.Fast, 12)]
    [InlineData(OfficeImageEncodingEffort.Balanced, 26)]
    [InlineData(OfficeImageEncodingEffort.Smallest, 26)]
    public void LittleMemoryStillCompressesEveryKindOfContentExactly(OfficeImageEncodingEffort effort, int megabytes) {
        OfficeRasterImage image = CreateMixedImage(700, 601);
        byte[] original = image.GetPixels();
        var options = new OfficeWebpEncodeOptions {
            Effort = effort, RetainedManagedBytes = OfficeRasterGuards.MaxDecodedBytes - original.Length - megabytes * 1024L * 1024L
        };

        byte[] encoded = OfficeWebpCodec.Encode(image, options);

        Assert.True(encoded.Length < original.Length / 2, $"{encoded.Length} of {original.Length} bytes");
        Assert.True(OfficeWebpCodec.TryDecode(encoded, out OfficeRasterImage? decoded));
        Assert.Equal(original, decoded!.GetPixels());
    }

    [Fact]
    public void LargeImagesAreCompressedExactlyAndCanBeCancelledMidway() {
        OfficeRasterImage image = CreateMixedImage(2300, 1901);
        byte[] original = image.GetPixels();

        byte[] encoded = OfficeWebpCodec.Encode(image);

        Assert.True(encoded.Length < original.Length / 2, $"{encoded.Length} of {original.Length} bytes");
        Assert.True(OfficeWebpCodec.TryDecode(encoded, out OfficeRasterImage? decoded));
        Assert.Equal(original, decoded!.GetPixels());
        byte[] lossy = OfficeWebpCodec.Encode(image, new OfficeWebpEncodeOptions { Mode = OfficeWebpEncodingMode.Lossy, Quality = 5 });
        Assert.True(lossy.Length < image.Width * image.Height, $"{lossy.Length} bytes with alpha");
        byte[] shown = OfficeRasterImage.Load(lossy).GetPixels();
        for (int i = 3; i < original.Length; i += 4) if (shown[i] != original[i]) Assert.Fail($"Alpha differs at pixel {i / 4}.");
        using var cancellation = new CancellationTokenSource();
        using var output = new MemoryStream();
        int blocks = 0;
        Assert.Throws<OperationCanceledException>(() => OfficeWebpCodec.EncodeTo(image, output, null, null, cancellation.Token,
            _ => { if (++blocks == 700) cancellation.Cancel(); }));
        Assert.Equal(700, blocks);
        Assert.Equal(0, output.Length);
    }

    /// <summary>Noise, a smooth gradient, line drawings with repeats, and partly transparent flat areas.</summary>
    private static OfficeRasterImage CreateMixedImage(int width, int height) {
        var random = new Random(7);
        var image = new OfficeRasterImage(width, height);
        for (int y = 0; y < height; y++) {
            for (int x = 0; x < width; x++) {
                bool left = x < width / 2;
                image.SetPixel(x, y, y < height / 3
                    ? left ? OfficeColor.FromRgb((byte)random.Next(256), (byte)random.Next(256), (byte)random.Next(256))
                        : OfficeColor.FromRgb((byte)(x * 255 / width), (byte)(y * 255 / height), (byte)((x + y) / 16 % 256))
                    : left ? (x * 7 + y * 3) % 40 < 3 || y % 24 == 0 ? OfficeColor.Black : OfficeColor.White
                        : OfficeColor.FromRgba((byte)(x / 50 * 40), 90, (byte)(y / 50 * 30), (byte)(255 - x / 90 * 20)));
            }
        }
        return image;
    }

    private static OfficeRasterImage CreateRepeatedImage(bool transparency) {
        var image = new OfficeRasterImage(257, 193);
        for (int y = 0; y < image.Height; y++) {
            for (int x = 0; x < image.Width; x++) {
                image.SetPixel(x, y, OfficeColor.FromRgba((byte)(x / 8 * 17), (byte)(y / 8 * 11),
                    (byte)(x / 8 * 17 + y / 8 * 11),
                    transparency ? (byte)((x + y) % 5 == 0 ? 0 : 160) : (byte)255));
            }
        }
        return image;
    }
}
