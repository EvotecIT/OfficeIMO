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

    [Fact]
    public void ProfilesLargerThanTheLimitTogetherAreStillRead() {
        const int size = 9 * 1024 * 1024;
        byte[] encoded = AddTags(Read("profiles.tif"), (700, size), (33723, size));

        OfficeImageMetadata metadata = OfficeImageMetadata.Read(encoded);

        AssertProfiles(metadata);
        Assert.Equal(size, metadata.XmpProfile!.Length);
        Assert.Equal(size, metadata.IptcProfile!.Length);
    }

    [Fact]
    public void UnreadableMetadataStillReportsTheColorProfileAndOrientation() {
        // Three tags share one 80 MiB value, so a copy of the metadata cannot fit in the working memory.
        const int size = 80 * 1024 * 1024;
        byte[] encoded = AddTags(Read("profiles.tif"), (700, size), (33723, -size), (33432, -size));
        encoded[FindEntry(encoded, 262) + 12] = 5; // device CMYK

        OfficeImageMetadataSnapshot snapshot = OfficeImageMetadataInspector.Inspect(encoded, OfficeImageFormat.Tiff);
        Assert.True(snapshot.HasColorRenderingMetadata);
        Assert.True((snapshot.Kinds & OfficeImageMetadataKinds.Icc) != 0);
        Assert.True(snapshot.HasDeviceCmyk);
        Assert.Equal(OfficeImageOrientation.Rotate90Clockwise, snapshot.Orientation);
        Assert.True((snapshot.Kinds & OfficeImageMetadataKinds.Orientation) != 0);
    }

    [Theory]
    [InlineData(4)]  // LONG
    [InlineData(16)] // LONG8
    public void WideIntegerTagsAreReportedLikeTheDecoderReadsThem(int type) {
        byte[] encoded = Read("profiles.tif");
        foreach (int tag in new[] { 262, 274 }) {
            int entry = FindEntry(encoded, tag);
            BitConverter.GetBytes((ushort)type).CopyTo(encoded, entry + 2);
            BitConverter.GetBytes(tag == 262 ? 5L : 6L).CopyTo(encoded, entry + 12);
        }

        OfficeImageMetadataSnapshot snapshot = OfficeImageMetadataInspector.Inspect(encoded, OfficeImageFormat.Tiff);
        Assert.True(snapshot.HasDeviceCmyk);
        Assert.Equal(OfficeImageOrientation.Rotate90Clockwise, snapshot.Orientation);
    }

    [Theory]
    [InlineData(OfficeImageMetadataPolicy.Strip)]
    [InlineData(OfficeImageMetadataPolicy.SelectiveCopy)]
    public void RemovingMetadataRewritesAFileWhoseMetadataCannotBeRead(OfficeImageMetadataPolicy policy) {
        byte[] encoded = AddTags(Read("profiles.tif"), (700, 64));
        int xmp = BitConverter.ToInt32(encoded, FindEntry(encoded, 700) + 12);
        "<private-location/>"u8.CopyTo(encoded.AsSpan(xmp));
        int exif = BitConverter.ToInt32(encoded, FindEntry(encoded, 34665) + 12);
        Array.Clear(encoded, exif + 8 + 4, 8); // the first Exif entry has no values
        // Without a rotation and a color profile, only the unreadable metadata is left to remove.
        encoded[FindEntry(encoded, 274) + 12] = 1;
        BitConverter.GetBytes((ushort)34676).CopyTo(encoded, FindEntry(encoded, 34675));
        Assert.Equal(OfficeImageOptimizationStatus.AlreadySuitable, OfficeImageOptimizer.Optimize(encoded, new OfficeImageOptimizationRequest(Width, Height) { OutputFormat = OfficeImageFormat.Tiff }).Status);
        Assert.True(encoded.AsSpan().IndexOf("<private-location/>"u8) >= 0);

        OfficeImageOptimizationResult result = OfficeImageOptimizer.Optimize(encoded, new OfficeImageOptimizationRequest(Width, Height) {
            OutputFormat = OfficeImageFormat.Tiff, MetadataPolicy = policy, MetadataSelection = OfficeImageMetadataKinds.Orientation
        });

        Assert.Equal(OfficeImageOptimizationStatus.Optimized, result.Status);
        Assert.True(result.Bytes.AsSpan().IndexOf("<private-location/>"u8) < 0);
        Assert.True(result.Bytes.AsSpan().IndexOf("Example Camera"u8) < 0);
    }

    [Fact]
    public void EmptyExifDirectoryDoesNotHideTheOtherProfiles() {
        byte[] encoded = Read("profiles.tif");
        int exif = BitConverter.ToInt32(encoded, FindEntry(encoded, 34665) + 12);
        Array.Clear(encoded, exif, 16);

        OfficeImageMetadata metadata = OfficeImageMetadata.Read(encoded);

        Assert.Equal(588, metadata.IccProfile!.Length);
        Assert.Null(metadata.GetExifValue(OfficeExifTag.DateTimeOriginal));
    }

    [Fact]
    public void ColorProfileOverTheCallerLimitIsReportedAsPresent() {
        byte[]? profile = OfficeImageMetadataInspector.ReadIccProfile(Read("profiles.tif"), OfficeImageFormat.Tiff, 100, CancellationToken.None, out bool hasProfile);

        Assert.Null(profile);
        Assert.True(hasProfile);
    }

    [Fact]
    public void IgnoringTheOrientationKeepsPixelsThatShareItsBytes() {
        byte[] encoded = Read("profiles.tif");
        int orientation = FindEntry(encoded, 274) + 12, strip = FindEntry(encoded, 273) + 12;
        BitConverter.GetBytes((uint)orientation).CopyTo(encoded, strip);
        Array.Resize(ref encoded, Math.Max(encoded.Length, orientation + Width * Height * 3));

        Assert.True(OfficeImageOrientationNormalizer.TryNormalizeToPng(encoded, applyEmbeddedOrientation: false, out byte[] png, out _));

        OfficeRasterImage image = OfficeRasterImage.Load(png);
        Assert.Equal((Width, Height), (image.Width, image.Height));
        Assert.Equal(6, image.GetPixel(0, 0).R);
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

    // Moves the first directory to the end of the file with more BYTE tags. A negative length reuses the previous tag's value.
    private static byte[] AddTags(byte[] encoded, params (int Tag, int Length)[] tags) {
        int directory = checked((int)BitConverter.ToUInt64(encoded, 8)), count = checked((int)BitConverter.ToUInt64(encoded, directory));
        var entries = Enumerable.Range(0, count).Select(index => encoded.AsSpan(directory + 8 + index * 20, 20).ToArray()).ToList();
        int end = encoded.Length, valueOffset = 0;
        foreach ((int tag, int length) in tags) {
            if (length > 0) {
                valueOffset = end;
                end += length;
            }
            var entry = new byte[20];
            BitConverter.GetBytes((ushort)tag).CopyTo(entry, 0);
            BitConverter.GetBytes((ushort)1).CopyTo(entry, 2);
            BitConverter.GetBytes((long)Math.Abs(length)).CopyTo(entry, 4);
            BitConverter.GetBytes((long)valueOffset).CopyTo(entry, 12);
            entries.Add(entry);
        }
        var result = new byte[end + 16 + entries.Count * 20];
        encoded.CopyTo(result, 0);
        BitConverter.GetBytes((long)end).CopyTo(result, 8);
        BitConverter.GetBytes((long)entries.Count).CopyTo(result, end);
        int position = end + 8;
        foreach (byte[] entry in entries.OrderBy(entry => BitConverter.ToUInt16(entry, 0))) {
            entry.CopyTo(result, position);
            position += 20;
        }
        return result;
    }

    private static int FindEntry(byte[] encoded, int tag) {
        int entry = checked((int)BitConverter.ToUInt64(encoded, 8)) + 8;
        while (BitConverter.ToUInt16(encoded, entry) != tag) entry += 20;
        return entry;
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
