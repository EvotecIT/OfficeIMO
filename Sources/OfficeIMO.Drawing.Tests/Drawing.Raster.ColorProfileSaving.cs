using System.Text;
using OfficeIMO.Drawing;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>A picture that is loaded, edited and saved keeps its colors: with its profile where that still fits, in sRGB otherwise.</summary>
public sealed class DrawingColorProfileSavingTests {
    private const string Rgb = "icc-dci-p3-matrix.icc";
    private const int Width = 40, Height = 24;

    [Theory]
    [InlineData(OfficeImageExportFormat.Jpeg)]
    [InlineData(OfficeImageExportFormat.Png)]
    [InlineData(OfficeImageExportFormat.Webp)]
    [InlineData(OfficeImageExportFormat.Tiff)]
    [InlineData(OfficeImageExportFormat.Avif)]
    public void LoadedPictureIsSavedWithItsProfileOnly(OfficeImageExportFormat format) {
        byte[] profile = Profile(Rgb);
        var metadata = new OfficeImageMetadata { IccProfile = profile, XmpProfile = Encoding.UTF8.GetBytes("<x:xmpmeta xmlns:x='adobe:ns:meta/'/>") };
        metadata.SetExifValue(OfficeExifTag.Software, "Camera");
        byte[] source = Picture().ToBytes(format, new OfficeRasterEncodingOptions { Metadata = metadata });

        OfficeRasterImage loaded = OfficeRasterImage.Load(source);
        byte[] saved = loaded.ToBytes(format);
        using var stream = new MemoryStream();
        loaded.Save(stream, format);

        Assert.Equal(saved, stream.ToArray());
        Assert.Equal(profile, loaded.Metadata!.IccProfile);
        Assert.Equal(1, Count(saved, profile, format));
        OfficeRasterImage again = OfficeRasterImage.Load(saved);
        Assert.Equal(profile, again.Metadata!.IccProfile);
        Assert.Null(again.Metadata.XmpProfile);
        Assert.Null(again.Metadata.GetExifValue(OfficeExifTag.Software));
        AssertClose(Shown(source), Shown(saved), format is OfficeImageExportFormat.Jpeg or OfficeImageExportFormat.Avif ? 3 : 0);
    }

    [Theory]
    [InlineData(OfficeImageExportFormat.Tga)]
    [InlineData(OfficeImageExportFormat.Bmp)]
    [InlineData(OfficeImageExportFormat.Icon)]
    public void FormatsWithoutAProfileGetSrgbColors(OfficeImageExportFormat format) {
        OfficeRasterImage picture = Tagged(Picture(), Rgb);

        OfficeRasterImage saved = OfficeRasterImage.Load(picture.ToBytes(format));

        AssertClose(Shown(picture.ToBytes(OfficeImageExportFormat.Png)), saved, 0);
        Assert.Equal(Picture().PixelBuffer, picture.PixelBuffer);
        Assert.Equal(Profile(Rgb), picture.Metadata!.IccProfile);
    }

    [Fact]
    public void OwnMetadataAndNoMetadataTurnTheProfileOff() {
        OfficeRasterImage picture = Tagged(Picture(), Rgb);
        byte[] own = picture.ToBytes(OfficeImageExportFormat.Jpeg, new OfficeRasterEncodingOptions { Metadata = new OfficeImageMetadata() });
        picture.Metadata = null;
        byte[] none = picture.ToBytes(OfficeImageExportFormat.Jpeg);

        Assert.Null(OfficeRasterImage.Load(own).Metadata!.IccProfile);
        Assert.Null(OfficeRasterImage.Load(none).Metadata!.IccProfile);
        Assert.Equal(OfficeRasterImage.Load(own).PixelBuffer, OfficeRasterImage.Load(none).PixelBuffer);
    }

    [Fact]
    public void CropResizeAndTurnKeepTheProfile() {
        OfficeRasterImage picture = Tagged(Picture(), Rgb);
        foreach (OfficeRasterImage edited in new[] {
            picture.Crop(2, 2, 20, 10), picture.Resize(20, 0), picture.Rotate(90), picture.Rotate(20), picture.Flip(true, false), picture.Clone(),
            picture.Apply(OfficeRasterFilter.Grayscale())
        }) {
            byte[] saved = edited.ToBytes(OfficeImageExportFormat.Png);
            Assert.Equal(Profile(Rgb), OfficeRasterImage.Load(saved).Metadata!.IccProfile);
            Assert.Equal(edited.PixelBuffer, OfficeRasterImage.Load(saved).PixelBuffer);
        }
    }

    [Theory]
    [InlineData(OfficeImageExportFormat.Jpeg, true)]
    [InlineData(OfficeImageExportFormat.Png, true)]
    [InlineData(OfficeImageExportFormat.Avif, false)] // stored without color planes
    public void GrayPixelsWithAnRgbProfileLookTheSame(OfficeImageExportFormat format, bool keepsProfile) {
        OfficeRasterImage gray = Tagged(Picture(), Rgb).Apply(OfficeRasterFilter.Grayscale());

        byte[] saved = gray.ToBytes(format);

        Assert.Equal(keepsProfile, OfficeRasterImage.Load(saved).Metadata?.IccProfile != null);
        Assert.True(OfficeRasterImageDecoder.TryDecode(saved, null, out OfficeRasterImage? shown, out OfficeRasterDecodeInfo info));
        Assert.Null(info.ColorNote);
        AssertClose(Shown(gray.ToBytes(OfficeImageExportFormat.Tiff)), shown!, 5);
    }

    [Fact]
    public void GrayProfileIsAppliedAndNotWrittenToColorOutput() {
        OfficeRasterImage gray = Tagged(Picture().Apply(OfficeRasterFilter.Grayscale()), GrayProfile());
        byte[] source = gray.ToBytes(OfficeImageExportFormat.Png, new OfficeRasterEncodingOptions { Metadata = gray.Metadata });
        OfficeRasterImage loaded = OfficeRasterImage.Load(source);
        Assert.NotNull(loaded.Metadata!.IccProfile);
        Assert.NotEqual(Shown(source).PixelBuffer, loaded.PixelBuffer);

        foreach (OfficeImageExportFormat format in new[] { OfficeImageExportFormat.Tiff, OfficeImageExportFormat.Png }) {
            OfficeRasterImage saved = OfficeRasterImage.Load(loaded.ToBytes(format));
            Assert.Null(saved.Metadata!.IccProfile);
            Assert.Equal(Shown(source).PixelBuffer, saved.PixelBuffer);
        }
    }

    [Theory]
    [InlineData("littlecms-cmyk-lut.icc")]
    [InlineData(null)]
    public void UnfitProfileIsLeftOut(string? name) {
        OfficeRasterImage picture = Tagged(Picture(), name == null ? new byte[200] : Profile(name));

        OfficeRasterImage saved = OfficeRasterImage.Load(picture.ToBytes(OfficeImageExportFormat.Png));

        Assert.Null(saved.Metadata!.IccProfile);
        Assert.Equal(Picture().PixelBuffer, saved.PixelBuffer);
    }

    [Fact]
    public void LoadedCmykPictureHasTheColorsOfItsProfileAndIsSavedWithoutIt() {
        byte[] plain = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "TestAssets", "JpegArithmeticColor", "b12-c0-p0-s0-a0-q90.jpg"));
        byte[] file = OfficeImageMetadata.Apply(plain, new OfficeImageMetadata { IccProfile = Profile("littlecms-cmyk-lut.icc") });
        Assert.NotEqual(Shown(plain).PixelBuffer, Shown(file).PixelBuffer);

        OfficeRasterImage loaded = OfficeRasterImage.Load(file);
        byte[] saved = loaded.ToBytes(OfficeImageExportFormat.Tiff, new OfficeRasterEncodingOptions { Metadata = OfficeImageMetadata.Read(file) });
        OfficeImageOptimizationResult optimized = OfficeImageOptimizer.Optimize(file, new OfficeImageOptimizationRequest(loaded.Width, loaded.Height) { OutputFormat = OfficeImageFormat.Png });

        Assert.Equal(Shown(file).PixelBuffer, loaded.PixelBuffer);
        Assert.Null(loaded.Metadata!.IccProfile);
        Assert.Null(OfficeImageMetadata.Read(saved).IccProfile);
        Assert.Equal(loaded.PixelBuffer, Shown(saved).PixelBuffer);
        Assert.Equal(loaded.PixelBuffer, Shown(optimized.Bytes).PixelBuffer);
        Assert.DoesNotContain(optimized.Metadata.Diagnostics, note => note.Code == "IMAGE_COLOR_PROFILE_NOT_APPLIED");
    }

    [Fact]
    public void RgbProfileOfAGrayFileIsLeftOut() {
        byte[] file = OfficeImageMetadata.Apply(OfficePngWriter.EncodeScanlines(4, 1, 8, 0, new byte[] { 0, 10, 80, 160, 240 }), new OfficeImageMetadata { IccProfile = Profile(Rgb) });

        byte[] saved = OfficeRasterImage.Load(file).Flip(true, false).Flip(true, false).ToBytes(OfficeImageExportFormat.Png);

        Assert.Null(OfficeRasterImage.Load(saved).Metadata!.IccProfile);
        Assert.Equal(Shown(file).PixelBuffer, Shown(saved).PixelBuffer);
    }

    [Fact]
    public void DrawingAnotherPictureMatchesTheColorsOfBoth() {
        OfficeRasterImage expectedInk = Shown(Tagged(Picture(), Rgb).ToBytes(OfficeImageExportFormat.Png));

        OfficeRasterImage same = Tagged(Picture(), Rgb);
        same.DrawImage(Tagged(Picture(), Rgb), 0, 0, Width, Height);
        Assert.Equal(Profile(Rgb), same.Metadata!.IccProfile);
        Assert.Equal(Picture().PixelBuffer, same.PixelBuffer);

        // A plain picture onto one with a profile: the target changes to sRGB and the caller's metadata object stays.
        OfficeRasterImage target = Tagged(Picture(), Rgb);
        OfficeImageMetadata original = target.Metadata!;
        target.DrawImage(new OfficeRasterImage(Width / 2, Height, OfficeColor.FromRgb(200, 30, 40)), 0, 0, Width / 2, Height);
        Assert.Null(target.Metadata!.IccProfile);
        Assert.NotNull(original.IccProfile);
        Assert.Equal(OfficeColor.FromRgb(200, 30, 40), target.GetPixel(3, 3));
        Assert.Equal(expectedInk.GetPixel(Width - 3, 5), target.GetPixel(Width - 3, 5));

        // The other way round, only what is drawn is converted.
        var plain = new OfficeRasterImage(Width, Height, OfficeColor.White);
        OfficeRasterImage source = Tagged(Picture(), Rgb);
        plain.DrawImage(source, 0, 0, Width, Height);
        Assert.Equal(expectedInk.PixelBuffer, plain.PixelBuffer);
        Assert.Equal(Picture().PixelBuffer, source.PixelBuffer);
    }

    [Fact]
    public void DrawnColorsAreSrgbAndBlackAndWhiteKeepTheProfile() {
        OfficeRasterImage picture = Tagged(Picture(), Rgb);
        picture.FillRectangle(0, 0, 8, 8, OfficeColor.White);
        picture.DrawLine(0, 0, 8, 8, OfficeColor.Black);
        Assert.NotNull(picture.Metadata!.IccProfile);

        picture.FillRectangle(0, 0, 8, 8, OfficeColor.FromRgb(200, 30, 40));

        Assert.Null(picture.Metadata!.IccProfile);
        Assert.Equal(OfficeColor.FromRgb(200, 30, 40), picture.GetPixel(3, 3));
        Assert.Null(Tagged(Picture(), Rgb).Rotate(20, OfficeColor.FromRgb(200, 30, 40)).Metadata!.IccProfile);
    }

    [Fact]
    public void BlackAndWhiteTiffTakesAPictureWithAProfile() {
        OfficeRasterImage page = Tagged(new OfficeRasterImage(Width, Height, OfficeColor.White), Rgb);
        page.FillRectangle(4, 4, 9, 9, OfficeColor.Black);

        byte[] saved = page.ToBytes(OfficeImageExportFormat.Tiff, new OfficeRasterEncodingOptions { Tiff = new OfficeTiffEncodeOptions { Compression = OfficeTiffCompression.CcittGroup4 } });

        Assert.Equal(page.PixelBuffer, OfficeRasterImage.Load(saved).PixelBuffer);
        Assert.Null(OfficeRasterImage.Load(saved).Metadata!.IccProfile);
    }

    [Fact]
    public void ScansKeepTheProfileAndComposedLayersAreSrgb() {
        OfficeRasterImage picture = Tagged(Picture(), Rgb);

        Assert.Equal(Profile(Rgb), OfficeScanProcessor.Process(picture).Image.Metadata!.IccProfile);
        OfficeImageLayer layer = OfficeImageLayer.FromRaster(picture, 0, 0, Width, Height);
        Assert.Equal(Shown(picture.ToBytes(OfficeImageExportFormat.Png)).PixelBuffer, layer.RasterImage!.PixelBuffer);
    }

    [Theory]
    [InlineData(OfficeImageExportFormat.Webp, true)]
    [InlineData(OfficeImageExportFormat.Tiff, true)]
    [InlineData(OfficeImageExportFormat.Webp, false)]
    [InlineData(OfficeImageExportFormat.Tiff, false)]
    public void FramesKeepASharedProfileAndAreConvertedOtherwise(OfficeImageExportFormat format, bool shared) {
        OfficeRasterImage first = Tagged(Picture(), Rgb), second = Picture().Flip(true, true);
        if (shared) second = Tagged(second, Rgb);
        var frames = new OfficeRasterFrames(new[] { new OfficeRasterFrame(first, TimeSpan.FromMilliseconds(80)), new OfficeRasterFrame(second, TimeSpan.FromMilliseconds(80)) });

        byte[] saved = frames.ToBytes(format);

        OfficeRasterFrames loaded = OfficeRasterFrames.Load(saved);
        Assert.True(OfficeRasterImageDecoder.TryDecodeFrames(saved, out OfficeRasterFrames? shown));
        for (int index = 0; index < 2; index++) {
            Assert.Equal(shared ? Profile(Rgb) : null, loaded[index].Image.Metadata?.IccProfile);
            Assert.Equal(Shown(frames[index].Image.ToBytes(OfficeImageExportFormat.Png)).PixelBuffer, shown![index].Image.PixelBuffer);
        }
        // Loading, resizing and saving again changes nothing about that.
        OfficeRasterFrames resized = OfficeRasterFrames.Load(loaded.Resize(Width / 2, 0).ToBytes(format));
        Assert.All(resized, frame => Assert.Equal(shared, frame.Image.Metadata?.IccProfile != null));
    }

    [Fact]
    public void ALaterTiffPageLoadsWithItsOwnProfile() {
        // Metadata of the caller goes to the first page only.
        byte[] file = new OfficeRasterFrames(new[] { new OfficeRasterFrame(Picture()), new OfficeRasterFrame(Picture()) })
            .ToBytes(OfficeImageExportFormat.Tiff, new OfficeRasterEncodingOptions { Metadata = new OfficeImageMetadata { IccProfile = Profile(Rgb) } });

        Assert.NotNull(OfficeRasterImage.Load(file).Metadata!.IccProfile);
        Assert.Null(OfficeRasterImage.Load(file, new OfficeRasterDecodeOptions { FrameIndex = 1 }).Metadata!.IccProfile);
        OfficeRasterFrames frames = OfficeRasterFrames.Load(file);
        Assert.NotNull(frames[0].Image.Metadata!.IccProfile);
        Assert.Null(frames[1].Image.Metadata);
    }

    [Theory]
    [InlineData(Rgb, true)]
    [InlineData("icc-rgb-lut-v4.icc", true)]
    [InlineData("littlecms-cmyk-lut.icc", false)]
    public void HeicLoadsWithItsStoredColorsAndProfile(string name, bool usable) {
        byte[] profile = Profile(name);
        byte[] color = HeicTestFixture.Box("colr", HeicTestFixture.Join(Encoding.ASCII.GetBytes("prof"), profile));
        byte[] file = HeicTestFixture.Create(new[] { HeicTestFixture.Tile(0, Width, Height, color) });
        var options = new OfficeRasterDecodeOptions { ImageCodec = new PictureCodec() };

        OfficeRasterImage loaded = OfficeRasterImage.Load(file, options);

        Assert.Equal(Picture().PixelBuffer, loaded.PixelBuffer);
        Assert.Equal(usable ? profile : null, loaded.Metadata?.IccProfile);
        Assert.Equal(usable, loaded.DecodeInfo!.ColorNote == null);
        Assert.True(OfficeRasterImageDecoder.TryDecode(file, options, out OfficeRasterImage? shown, out _));
        Assert.Equal(!usable, Picture().PixelBuffer.AsSpan().SequenceEqual(shown!.PixelBuffer));
        Assert.Equal(shown.PixelBuffer, Shown(loaded.ToBytes(OfficeImageExportFormat.Png)).PixelBuffer);
        Assert.Equal(usable ? profile : null, OfficeRasterFrames.Load(file, options)[0].Image.Metadata?.IccProfile);
    }

    [Fact]
    public void ProfileTooLargeToConvertIsStillWritten() {
        // A picture of 16 million pixels and the tables of a 4 MiB profile exceed the memory limit together.
        byte[] small = Profile(Rgb), profile = new byte[4 * 1024 * 1024];
        small.CopyTo(profile, 0);
        for (int i = 0; i < 4; i++) profile[i] = (byte)(profile.Length >> (24 - i * 8));
        OfficeRasterImage picture = Tagged(new OfficeRasterImage(4000, 4000, OfficeColor.FromRgb(230, 60, 40)), profile);

        byte[] saved = picture.ToBytes(OfficeImageExportFormat.Png, new OfficeRasterEncodingOptions { Png = new OfficePngEncodeOptions { Compression = OfficePngCompression.Fastest } });

        Assert.Equal(1, Count(saved, profile, OfficeImageExportFormat.Png));
        Assert.Contains("Metadata", Assert.Throws<ArgumentException>(() => picture.ToBytes(OfficeImageExportFormat.Bmp)).Message);
        Assert.Contains("Metadata", Assert.Throws<ArgumentException>(() => picture.FillRectangle(0, 0, 5, 5, OfficeColor.Red)).Message);

        // Only the color model is left of this one, so it is damaged and must not reach the file.
        Array.Clear(profile, 0, 16);
        Array.Clear(profile, 20, 200);
        Assert.Null(OfficeImageMetadata.Read(Tagged(picture, profile).ToBytes(OfficeImageExportFormat.Png, new OfficeRasterEncodingOptions {
            Png = new OfficePngEncodeOptions { Compression = OfficePngCompression.Fastest }
        })).IccProfile);
    }

    [Fact]
    public void JpegBackgroundOfATransparentPictureIsAnSrgbColor() {
        OfficeColor background = OfficeColor.FromRgb(200, 100, 50);
        var options = new OfficeRasterEncodingOptions { Jpeg = new OfficeJpegEncodeOptions { Background = background, Quality = 100 } };

        OfficeColor shown = Shown(Tagged(new OfficeRasterImage(16, 16), Rgb).ToBytes(OfficeImageExportFormat.Jpeg, options)).GetPixel(8, 8);

        Assert.InRange(Math.Abs(shown.R - background.R) + Math.Abs(shown.G - background.G) + Math.Abs(shown.B - background.B), 0, 4);
        Assert.NotNull(OfficeRasterImage.Load(Tagged(Picture(), Rgb).ToBytes(OfficeImageExportFormat.Jpeg, options)).Metadata!.IccProfile);
    }

    [Fact]
    public void OperationsThatDrawNothingKeepTheProfile() {
        OfficeRasterImage picture = Tagged(Picture(), Rgb);
        picture.FillRectangle(0, 0, 0, 5, OfficeColor.Red);
        picture.DrawImage(new OfficeRasterImage(2, 2, OfficeColor.Red), 0, 0, 0, 5);
        picture.DrawText("", 0, 0, 20, 20, OfficeColor.Red);
        Assert.ThrowsAny<OperationCanceledException>(() => picture.FillRectangle(0, 0, 5, 5, OfficeColor.Red, new CancellationToken(true)));
        Assert.ThrowsAny<OperationCanceledException>(() => picture.DrawImage(new OfficeRasterImage(2, 2, OfficeColor.Red), 0, 0, 5, 5, 1, new CancellationToken(true)));

        Assert.Throws<ArgumentOutOfRangeException>(() => picture.DrawText("A", 0, 0, 0, 20, OfficeColor.Red));

        Assert.Equal(Picture().PixelBuffer, picture.PixelBuffer);
        Assert.Equal(Profile(Rgb), picture.Metadata!.IccProfile);
        Assert.Equal(Profile(Rgb), picture.Rotate(90, OfficeColor.Red).Metadata!.IccProfile);
    }

    [Fact]
    public void FillingThePictureDropsTheProfileOfTheOldPixels() {
        OfficeRasterImage picture = Tagged(Picture(), Rgb);

        picture.Fill(OfficeColor.FromRgb(200, 30, 40));

        Assert.Equal(OfficeColor.FromRgb(200, 30, 40), Shown(picture.ToBytes(OfficeImageExportFormat.Png)).GetPixel(3, 3));
    }

    [Fact]
    public void ColorAddedToAPictureWithAGrayProfileKeepsTheGrayTones() {
        OfficeRasterImage Gray() => Tagged(Picture().Apply(OfficeRasterFilter.Grayscale()), GrayProfile());
        OfficeRasterImage tones = Gray().ToSrgb();

        OfficeRasterImage drawn = Gray();
        drawn.DrawImage(Tagged(new OfficeRasterImage(4, 4, OfficeColor.Red), GrayProfile()), 0, 0, 4, 4);
        Assert.Equal(tones.GetPixel(30, 9), Shown(drawn.ToBytes(OfficeImageExportFormat.Png)).GetPixel(30, 9));

        byte[] sepia = Gray().Apply(OfficeRasterFilter.Sepia()).ToBytes(OfficeImageExportFormat.Png);
        Assert.Equal(tones.Apply(OfficeRasterFilter.Sepia()).PixelBuffer, Shown(sepia).PixelBuffer);
    }

    [Fact]
    public void GifFramesAreConvertedWithTheirOwnProfiles() {
        const string table = "icc-rgb-lut-v4.icc";
        string?[] names = { table, table, null, Rgb, table };
        OfficeRasterFrame[] frames = names.Select((name, index) => {
            var image = new OfficeRasterImage(4, 4, OfficeColor.FromRgb(200, (byte)(index * 20), 40));
            return new OfficeRasterFrame(name == null ? image : Tagged(image, name), TimeSpan.FromMilliseconds(50));
        }).ToArray();

        OfficeRasterFrames saved = OfficeRasterFrames.Load(new OfficeRasterFrames(frames).ToBytes(OfficeImageExportFormat.Gif));

        for (int index = 0; index < names.Length; index++)
            Assert.Equal(Shown(frames[index].Image.ToBytes(OfficeImageExportFormat.Png)).PixelBuffer, saved[index].Image.PixelBuffer);
    }

    [Fact]
    public void TinyWebpKeepsItsProfile() {
        byte[] saved = Tagged(new OfficeRasterImage(1, 1, OfficeColor.Black), Rgb).ToBytes(OfficeImageExportFormat.Webp,
            new OfficeRasterEncodingOptions { WriteResolutionMetadata = false });

        Assert.Equal(Profile(Rgb), OfficeRasterImage.Load(saved).Metadata!.IccProfile);
    }

    [Fact]
    public void WebpChecksTheMemoryOfAGrowingStreamWithTheProfile() {
        OfficeRasterImage picture = Tagged(Picture(), "icc-rgb-lut-v4.icc");
        int plain = Picture().ToBytes(OfficeImageExportFormat.Webp).Length;
        using var destination = new MemoryStream(96 << 20);
        destination.Position = destination.Capacity - plain - 16;

        Assert.Throws<ArgumentException>(() => picture.Save(destination, OfficeImageExportFormat.Webp));

        Assert.Equal(96 << 20, destination.Capacity);
    }

    private sealed class PictureCodec : IOfficeRasterImageCodec {
        public bool TryDecode(byte[] bytes, string? contentType, out OfficeRasterImage? image) {
            image = Picture();
            return true;
        }
    }

    private static OfficeRasterImage Picture() {
        var picture = new OfficeRasterImage(Width, Height, OfficeColor.White);
        for (int y = 0; y < Height; y++)
            for (int x = 0; x < Width; x++) picture.SetPixel(x, y, OfficeColor.FromRgb((byte)(40 + x * 5), (byte)(60 + y * 4), (byte)(200 - x * 3)));
        return picture;
    }

    private static OfficeRasterImage Tagged(OfficeRasterImage image, string profile) => Tagged(image, Profile(profile));

    private static OfficeRasterImage Tagged(OfficeRasterImage image, byte[] profile) {
        image.Metadata = new OfficeImageMetadata { IccProfile = profile };
        return image;
    }

    /// <summary>What documents and other programs show: the picture with its profile applied.</summary>
    private static OfficeRasterImage Shown(byte[] file) {
        Assert.True(OfficeRasterImageDecoder.TryDecode(file, null, out OfficeRasterImage? shown, out _));
        return shown!;
    }

    private static int Count(byte[] file, byte[] profile, OfficeImageExportFormat format) {
        // PNG compresses the profile, so its chunk name is counted.
        byte[] pattern = format == OfficeImageExportFormat.Png ? Encoding.ASCII.GetBytes("iCCP") : profile;
        int count = 0;
        for (int start = 0, found; (found = file.AsSpan(start).IndexOf(pattern)) >= 0; start += found + pattern.Length) count++;
        return count;
    }

    private static void AssertClose(OfficeRasterImage expected, OfficeRasterImage actual, double averageDifference) {
        Assert.Equal((expected.Width, expected.Height), (actual.Width, actual.Height));
        Assert.InRange(expected.PixelBuffer.Zip(actual.PixelBuffer, (a, b) => Math.Abs(a - b)).Average(), 0, averageDifference);
    }

    /// <summary>A minimal gray profile with a gamma of 1.0.</summary>
    private static byte[] GrayProfile() {
        var profile = new byte[128 + 4 + 2 * 12 + 20 + 12];
        Put(0, profile.Length); Put(8, 0x02400000); Text(12, "mntrGRAYXYZ "); Text(36, "acsp");
        Put(68, 0xF6D6); Put(72, 0x10000); Put(76, 0xD32D);
        Put(128, 2);
        Text(132, "wtpt"); Put(136, 156); Put(140, 20);
        Text(144, "kTRC"); Put(148, 176); Put(152, 12);
        Text(156, "XYZ "); Put(164, 0xF6D6); Put(168, 0x10000); Put(172, 0xD32D);
        Text(176, "curv");
        return profile;

        void Text(int offset, string value) => Encoding.ASCII.GetBytes(value).CopyTo(profile, offset);
        void Put(int offset, int value) {
            for (int i = 0; i < 4; i++) profile[offset + i] = (byte)(value >> (24 - i * 8));
        }
    }

    private static byte[] Profile(string name) =>
        File.ReadAllBytes(Path.Combine(RepositoryTestPaths.Find(), "Sources", "OfficeIMO.Drawing.Tests", "TestAssets", "IccColorCorpus", name));
}
