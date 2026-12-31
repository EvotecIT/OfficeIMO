using OfficeIMO.Drawing;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class DrawingTiffLargePictureTests {
    [Theory]
    [InlineData(OfficeTiffCompression.Lzw, OfficeTiffPredictor.Horizontal)]
    [InlineData(OfficeTiffCompression.Deflate, OfficeTiffPredictor.Horizontal)]
    [InlineData(OfficeTiffCompression.Deflate, OfficeTiffPredictor.None)]
    public void APictureTooLargeToCompressAtOnceKeepsItsPixels(OfficeTiffCompression compression, OfficeTiffPredictor predictor) {
        OfficeRasterImage picture = CreatePhoto(4000, 3001);
        var options = new OfficeRasterEncodingOptions();
        options.Tiff.Compression = compression;
        options.Tiff.Predictor = predictor;

        byte[] tiff = picture.ToBytes(OfficeImageExportFormat.Tiff, options);

        Assert.True(picture.PixelBuffer.AsSpan().SequenceEqual(OfficeRasterImage.Load(tiff).PixelBuffer));
        Assert.Equal(3001, Assert.Single(OfficeRasterImage.Inspect(tiff).Frames).Height);
    }

    [Fact]
    public void APhotoOfMoreThan128MiBOfPixelsSavesAndLoadsWithTheDefaultSettings() {
        OfficeRasterImage picture = CreatePhoto(7000, 5000);

        byte[] tiff = picture.ToBytes(OfficeImageExportFormat.Tiff);
        Assert.True(picture.PixelBuffer.AsSpan().SequenceEqual(OfficeRasterImage.Load(tiff).PixelBuffer));

        var uncompressed = new OfficeRasterEncodingOptions();
        uncompressed.Tiff.Compression = OfficeTiffCompression.None;
        using var output = new MemoryStream();
        picture.Save(output, OfficeImageExportFormat.Tiff, uncompressed);
        Assert.True(output.Length > picture.PixelBuffer.LongLength);

        uncompressed.MaxEncodedBytes = 128L * 1024L * 1024L;
        Assert.Throws<OfficeLimitExceededException>(() => picture.ToBytes(OfficeImageExportFormat.Tiff, uncompressed));
    }

    // Slow gradients with a little noise, which PackBits can't shorten.
    private static OfficeRasterImage CreatePhoto(int width, int height) {
        var pixels = new byte[width * height * 4];
        new Random(7).NextBytes(pixels);
        for (int y = 0, offset = 0; y < height; y++) {
            for (int x = 0; x < width; x++, offset += 4) {
                pixels[offset] = (byte)((pixels[offset] & 7) + x / 40);
                pixels[offset + 1] = (byte)((pixels[offset + 1] & 7) + y / 40);
                pixels[offset + 2] = (byte)((pixels[offset + 2] & 7) + (x + y) / 80);
                pixels[offset + 3] = 255;
            }
        }
        return OfficeRasterImage.FromOwnedRgba32(width, height, pixels);
    }
}
