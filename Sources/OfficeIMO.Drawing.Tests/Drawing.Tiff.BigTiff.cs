using OfficeIMO.Drawing;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class BigTiffTests {
    private const int Width = 56, Height = 40;

    [Fact]
    public void BigEndianTiledPagesDecodeExactly() {
        OfficeRasterFrames pages = OfficeRasterFrames.Load(Read("big-endian-tiled-pages.tif"));

        Assert.Equal(2, pages.Count);
        for (int y = 0; y < Height; y++) for (int x = 0; x < Width; x++) {
            OfficeColor expected = Expected(x, y);
            Assert.Equal(expected, pages[0].Image.GetPixel(x, y));
            Assert.Equal(OfficeColor.FromRgb((byte)(255 - expected.R), (byte)(255 - expected.G), (byte)(255 - expected.B)), pages[1].Image.GetPixel(x, y));
        }
    }

    [Fact]
    public void SubsampledJpegStripsKeepTheirColors() {
        OfficeRasterImage image = OfficeRasterImage.Load(Read("jpeg-ycbcr-strips.tif"));

        Assert.Equal((Width, Height), (image.Width, image.Height));
        long difference = 0;
        for (int y = 0; y < Height; y++) for (int x = 0; x < Width; x++) {
            OfficeColor expected = Expected(x, y), actual = image.GetPixel(x, y);
            difference += Math.Abs(expected.R - actual.R) + Math.Abs(expected.G - actual.G) + Math.Abs(expected.B - actual.B);
        }
        Assert.InRange(difference / (double)(Width * Height * 3), 0D, 4D);
    }

    [Fact]
    public void ProfilesDensityAndOrientationAreReadAndSurviveSavingAsClassicTiff() {
        byte[] encoded = Read("profiles.tif");
        OfficeRasterImage image = OfficeRasterImage.Load(encoded);

        Assert.Equal((Height, Width), (image.Width, image.Height));
        Assert.Equal(Expected(0, Height - 1), image.GetPixel(0, 0));

        OfficeImageMetadata metadata = OfficeImageMetadata.Read(encoded);
        AssertProfiles(metadata);
        Assert.Equal(300D, metadata.HorizontalResolution);
        Assert.Equal((ushort)6, metadata.GetExifValue(OfficeExifTag.Orientation)!.Value);

        Assert.NotNull(image.Metadata);
        byte[] saved = image.ToBytes(OfficeImageExportFormat.Tiff, new OfficeRasterEncodingOptions { Metadata = image.Metadata });
        AssertProfiles(OfficeImageMetadata.Read(saved));
        Assert.Equal(image.GetPixels(), OfficeRasterImage.Load(saved).GetPixels());
    }

    [Fact]
    public void EditingProfilesInPlaceIsRefusedInsteadOfDamagingTheFile() {
        byte[] encoded = Read("profiles.tif");

        Assert.Throws<NotSupportedException>(() => OfficeImageMetadata.Apply(encoded, OfficeImageMetadata.Read(encoded)));
    }

    [Theory]
    [InlineData(4)]  // offset size
    [InlineData(8)]  // first directory
    [InlineData(-8)] // directory entry count
    public void DamagedHeadersAreReportedAsInvalidImages(int position) {
        byte[] encoded = Read("jpeg-ycbcr-strips.tif");
        int directory = checked((int)BitConverter.ToUInt64(encoded, 8));
        int target = position < 0 ? directory : position;
        for (int index = 0; index < (position == 4 ? 2 : 8); index++) encoded[target + index] = 0xFF;

        Assert.Throws<InvalidDataException>(() => OfficeRasterFrames.Load(encoded));
    }

    private static void AssertProfiles(OfficeImageMetadata metadata) {
        Assert.Equal(588, metadata.IccProfile!.Length);
        Assert.Equal("Example Camera", metadata.GetExifValue(OfficeExifTag.Make)!.Value);
        Assert.Equal("2025:01:02 03:04:05", metadata.GetExifValue(OfficeExifTag.DateTimeOriginal)!.Value);
    }

    private static OfficeColor Expected(int x, int y) => x >= 16 && x < 40 && y >= 10 && y < 20
        ? OfficeColor.FromRgb(220, 30, 40)
        : OfficeColor.FromRgb((byte)(x * 4), (byte)(y * 6), (byte)((x + y) * 2));

    private static byte[] Read(string name) => File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "TestAssets", "BigTiff", name));
}
