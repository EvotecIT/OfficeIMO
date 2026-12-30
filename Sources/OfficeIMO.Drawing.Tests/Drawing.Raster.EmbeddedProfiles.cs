using System.Text;
using OfficeIMO.Drawing;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>Pictures with an embedded ICC profile show their sRGB colors wherever the engine draws or converts them.</summary>
public sealed class DrawingEmbeddedProfileTests {
    private const int Width = 24, Height = 8;

    [Theory]
    [InlineData(OfficeImageExportFormat.Png, "icc-dci-p3-matrix.icc")]
    [InlineData(OfficeImageExportFormat.Png, "icc-rgb-lut-v4.icc")]
    [InlineData(OfficeImageExportFormat.Jpeg, "icc-dci-p3-matrix.icc")]
    [InlineData(OfficeImageExportFormat.Webp, "icc-dci-p3-matrix.icc")]
    [InlineData(OfficeImageExportFormat.Tiff, "icc-dci-p3-matrix.icc")]
    public void DecodingAppliesTheProfileWhileLoadKeepsTheStoredColors(OfficeImageExportFormat format, string profileName) {
        byte[] profile = Profile(profileName);
        byte[] encoded = Encode(format, profile);

        OfficeRasterImage stored = OfficeRasterImage.Load(encoded);
        Assert.True(OfficeRasterImageDecoder.TryDecode(encoded, null, out OfficeRasterImage? shown, out OfficeRasterDecodeInfo info));

        Assert.Null(info.ColorNote);
        Assert.Equal(profile, stored.Metadata!.IccProfile);
        AssertClose(Converted(stored, profile), shown!, 1);
        Assert.NotEqual(stored.PixelBuffer, shown!.PixelBuffer);
    }

    [Theory]
    [InlineData(OfficeImageExportFormat.Png, "littlecms-cmyk-lut.icc")]
    [InlineData(OfficeImageExportFormat.Jpeg, "littlecms-cmyk-lut.icc")]
    [InlineData(OfficeImageExportFormat.Jpeg, "littlecms-3clr-mab.icc")]
    public void ProfileOfAnotherColorModelLeavesTheColorsAndIsReported(OfficeImageExportFormat format, string profileName) {
        byte[] encoded = Encode(format, Profile(profileName));

        Assert.True(OfficeRasterImageDecoder.TryDecode(encoded, null, out OfficeRasterImage? shown, out OfficeRasterDecodeInfo info));

        Assert.Equal(OfficeRasterDecodeInfo.ColorProfileNotAppliedMessage, info.ColorNote);
        Assert.Equal(OfficeRasterImage.Load(encoded).PixelBuffer, shown!.PixelBuffer);
    }

    [Fact]
    public void EveryTiffPageUsesItsOwnProfile() {
        byte[] profile = Profile("icc-dci-p3-matrix.icc");
        // The writer stores metadata on the first page only.
        byte[] encoded = new OfficeRasterFrames(new[] { new OfficeRasterFrame(Picture()), new OfficeRasterFrame(Picture()) })
            .ToBytes(OfficeImageExportFormat.Tiff, new OfficeRasterEncodingOptions { Metadata = new OfficeImageMetadata { IccProfile = profile } });

        Assert.True(OfficeRasterImageDecoder.TryDecode(encoded, new OfficeRasterDecodeOptions { FrameIndex = 0 }, out OfficeRasterImage? first, out _));
        Assert.True(OfficeRasterImageDecoder.TryDecode(encoded, new OfficeRasterDecodeOptions { FrameIndex = 1 }, out OfficeRasterImage? second, out _));

        AssertClose(Converted(Picture(), profile), first!, 1);
        Assert.Equal(Picture().PixelBuffer, second!.PixelBuffer);
    }

    [Fact]
    public void EveryFrameOfAnAnimatedWebpUsesTheProfile() {
        byte[] profile = Profile("icc-dci-p3-matrix.icc");
        var second = new OfficeRasterImage(Width, Height, OfficeColor.FromRgb(20, 180, 90));
        byte[] encoded = new OfficeRasterFrames(new[] { new OfficeRasterFrame(Picture(), TimeSpan.FromMilliseconds(100)), new OfficeRasterFrame(second, TimeSpan.FromMilliseconds(100)) })
            .ToBytes(OfficeImageExportFormat.Webp, new OfficeRasterEncodingOptions { Metadata = new OfficeImageMetadata { IccProfile = profile } });

        Assert.True(OfficeRasterImageDecoder.TryDecodeFrames(encoded, out OfficeRasterFrames? frames));

        AssertClose(Converted(Picture(), profile), frames![0].Image, 1);
        AssertClose(Converted(second, profile), frames[1].Image, 1);
    }

    [Fact]
    public void RgbProfileOfCmykSamplesIsNotAppliedAndReported() {
        byte[] jpeg = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "TestAssets", "JpegArithmeticColor", "b12-c0-p0-s0-a0-q90.jpg"));
        byte[] profile = Profile("icc-dci-p3-matrix.icc");
        byte[] segment = Encoding.ASCII.GetBytes("ICC_PROFILE\0\u0001\u0001").Concat(profile).ToArray();
        byte[] header = { 0xFF, 0xE2, (byte)((segment.Length + 2) >> 8), (byte)(segment.Length + 2) };
        byte[] tagged = jpeg.Take(2).Concat(header).Concat(segment).Concat(jpeg.Skip(2)).ToArray();
        Assert.True(OfficeRasterImageDecoder.TryDecode(jpeg, out OfficeRasterImage? untagged));

        Assert.True(OfficeRasterImageDecoder.TryDecode(tagged, null, out OfficeRasterImage? shown, out OfficeRasterDecodeInfo info));

        Assert.Equal(OfficeRasterDecodeInfo.ColorProfileNotAppliedMessage, info.ColorNote);
        Assert.Equal(untagged!.PixelBuffer, shown!.PixelBuffer);
    }

    [Fact]
    public void RgbProfileOfAGrayPngIsNotAppliedAndReported() {
        byte[] gray = OfficePngWriter.EncodeScanlines(4, 1, 8, 0, new byte[] { 0, 10, 80, 160, 240 });
        byte[] tagged = OfficeImageMetadata.Apply(gray, new OfficeImageMetadata { IccProfile = Profile("icc-dci-p3-matrix.icc") });
        Assert.True(OfficeRasterImageDecoder.TryDecode(gray, out OfficeRasterImage? untagged));

        Assert.True(OfficeRasterImageDecoder.TryDecode(tagged, null, out OfficeRasterImage? shown, out OfficeRasterDecodeInfo info));

        Assert.Equal(OfficeRasterDecodeInfo.ColorProfileNotAppliedMessage, info.ColorNote);
        Assert.Equal(untagged!.PixelBuffer, shown!.PixelBuffer);
    }

    [Fact]
    public void JpegXrProfileIsAppliedToTheSourceSamples() {
        byte[] original = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "TestAssets", "JpegXr", "extended-f16-3c-spatial-q0-alpha0.jxr"));
        byte[] profile = Profile("icc-dci-p3-matrix.icc");
        Assert.True(OfficeIccColorProfile.TryCreate(profile, out OfficeIccColorProfile? source));
        Assert.True(OfficeIccRasterConverter.TryDecodeToSrgb(original, source!, new OfficeRasterDecodeOptions(), out OfficeRasterImage? expected));

        Assert.True(OfficeRasterImageDecoder.TryDecode(WithJpegXrProfile(original, profile), null, out OfficeRasterImage? shown, out OfficeRasterDecodeInfo info));

        Assert.Null(info.ColorNote);
        Assert.Equal(expected!.PixelBuffer, shown!.PixelBuffer);

        // Three components of another color model are no RGB samples.
        byte[] other = WithJpegXrProfile(original, Profile("littlecms-3clr-mab.icc"));
        Assert.True(OfficeRasterImageDecoder.TryDecode(other, null, out shown, out info));
        Assert.Equal(OfficeRasterDecodeInfo.ColorProfileNotAppliedMessage, info.ColorNote);
        Assert.Equal(OfficeRasterImage.Load(other).PixelBuffer, shown!.PixelBuffer);
    }

    [Fact]
    public void SvgReportsAProfileItLosesOnlyWhenThePictureIsWrittenAnew() {
        byte[] encoded = Encode(OfficeImageExportFormat.Png, Profile("littlecms-cmyk-lut.icc"));
        Assert.Empty(Notes("image/png"));
        Assert.Equal(OfficeRasterDecodeInfo.ColorProfileNotAppliedMessage, Assert.Single(Notes("image/tiff")).Message);

        List<OfficeDiagnostic> Notes(string contentType) {
            var diagnostics = new List<OfficeDiagnostic>();
            Assert.True(OfficeSvgImageRenderer.TryCreateNearestDataUri(contentType, encoded, new OfficeRasterImageFallbackCodec(null, diagnostics), int.MaxValue, default, out _));
            return diagnostics;
        }
    }

    [Fact]
    public void AvifProfileReplacesTheCodePointsAndAnUnusableOneIsReported() {
        byte[] original = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "TestAssets", "Avif", "avif-opaque.avif"));
        byte[] profile = Profile("icc-dci-p3-matrix.icc");
        Assert.True(OfficeRasterImageDecoder.TryDecode(original, out OfficeRasterImage? untagged));

        Assert.True(OfficeRasterImageDecoder.TryDecode(WithProfile(original, profile), null, out OfficeRasterImage? shown, out OfficeRasterDecodeInfo info));
        Assert.Null(info.ColorNote);
        // The decoder converts before it rounds to eight bits, so dark saturated colors can be a few levels apart.
        OfficeRasterImage expected = Converted(untagged!, profile);
        Assert.Equal((expected.Width, expected.Height), (shown!.Width, shown.Height));
        Assert.InRange(shown.PixelBuffer.Zip(expected.PixelBuffer, (a, b) => Math.Abs(a - b)).Average(), 0, 0.75);
        Assert.NotEqual(untagged!.PixelBuffer, shown.PixelBuffer);

        Assert.True(OfficeRasterImageDecoder.TryDecode(WithProfile(original, new byte[200]), null, out shown, out info));
        Assert.Equal(OfficeRasterDecodeInfo.ColorProfileNotAppliedMessage, info.ColorNote);
        Assert.Equal(untagged.PixelBuffer, shown!.PixelBuffer);
    }

    /// <summary>Puts an ICC color property in the place of the code points and moves the picture data accordingly.</summary>
    private static byte[] WithProfile(byte[] avif, byte[] profile) {
        int color = Tag(avif, "colr") - 4, length = Read(avif, color), growth = 12 + profile.Length - length;
        byte[] property = Number(12 + profile.Length).Concat(Encoding.ASCII.GetBytes("colrprof")).Concat(profile).ToArray();
        byte[] result = avif.Take(color).Concat(property).Concat(avif.Skip(color + length)).ToArray();
        foreach (string type in new[] { "meta", "iprp", "ipco" }) Add(result, Tag(result, type) - 4, growth);
        Add(result, Tag(result, "iloc") + 4 + 14, growth);
        return result;
    }

    [Fact]
    public void RgbProfileOfAGrayJpegXrIsNotUsedForItsFrames() {
        byte[] plain = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "TestAssets", "JpegXr", "l-19x13-spatial-overlap0-alpha0.jxr"));

        OfficeRasterFrames frames = OfficeRasterFrames.Load(WithJpegXrProfile(plain, Profile("icc-dci-p3-matrix.icc")));

        Assert.Equal(OfficeRasterFrames.Load(plain).ToBytes(OfficeImageExportFormat.Png), frames.ToBytes(OfficeImageExportFormat.Png));
    }

    /// <summary>Appends a copy of the directory that also names the profile.</summary>
    private static byte[] WithJpegXrProfile(byte[] jxr, byte[] profile) {
        byte[] padded = jxr.Concat(new byte[jxr.Length % 2]).ToArray();
        int directory = BitConverter.ToInt32(padded, 4), count = BitConverter.ToUInt16(padded, directory), start = padded.Length;
        int profileOffset = start + 2 + (count + 1) * 12 + 4;
        var entries = Enumerable.Range(0, count).Select(index => padded.Skip(directory + 2 + index * 12).Take(12).ToArray()).ToList();
        entries.Add(new byte[] { 0x73, 0x87, 7, 0 }.Concat(BitConverter.GetBytes(profile.Length)).Concat(BitConverter.GetBytes(profileOffset)).ToArray());
        BitConverter.GetBytes(start).CopyTo(padded, 4);
        return padded.Concat(BitConverter.GetBytes((ushort)entries.Count)).Concat(entries.OrderBy(entry => BitConverter.ToUInt16(entry, 0)).SelectMany(entry => entry))
            .Concat(new byte[4]).Concat(profile).ToArray();
    }

    private static void Add(byte[] bytes, int offset, int growth) => Number(Read(bytes, offset) + growth).CopyTo(bytes, offset);
    private static int Read(byte[] bytes, int offset) => bytes[offset] << 24 | bytes[offset + 1] << 16 | bytes[offset + 2] << 8 | bytes[offset + 3];
    private static byte[] Number(int value) => new[] { (byte)(value >> 24), (byte)(value >> 16), (byte)(value >> 8), (byte)value };
    private static int Tag(byte[] bytes, string type) => Encoding.ASCII.GetString(bytes).IndexOf(type, StringComparison.Ordinal);

    private static byte[] Encode(OfficeImageExportFormat format, byte[] profile) => Picture().ToBytes(format, new OfficeRasterEncodingOptions {
        Metadata = new OfficeImageMetadata { IccProfile = profile }
    });

    private static OfficeRasterImage Picture() {
        var picture = new OfficeRasterImage(Width, Height, OfficeColor.White);
        for (int y = 0; y < Height; y++)
            for (int x = 0; x < Width; x++) picture.SetPixel(x, y, OfficeColor.FromRgb((byte)(x * 11), (byte)(y * 36), (byte)(255 - x * 7 - y * 10)));
        return picture;
    }

    private static OfficeRasterImage Converted(OfficeRasterImage stored, byte[] profile) {
        byte[] samples = stored.PixelBuffer.Where((_, index) => index % 4 != 3).ToArray();
        Assert.Equal(OfficeIccRasterConversionStatus.Converted,
            OfficeIccRasterConverter.TryConvertToSrgb(samples, stored.Width, stored.Height, profile, null, out OfficeRasterImage? converted));
        return converted!;
    }

    private static void AssertClose(OfficeRasterImage expected, OfficeRasterImage actual, int tolerance) {
        Assert.Equal((expected.Width, expected.Height), (actual.Width, actual.Height));
        Assert.InRange(expected.PixelBuffer.Zip(actual.PixelBuffer, (a, b) => Math.Abs(a - b)).Max(), 0, tolerance);
    }

    private static byte[] Profile(string name) =>
        File.ReadAllBytes(Path.Combine(RepositoryTestPaths.Find(), "Sources", "OfficeIMO.Drawing.Tests", "TestAssets", "IccColorCorpus", name));
}
