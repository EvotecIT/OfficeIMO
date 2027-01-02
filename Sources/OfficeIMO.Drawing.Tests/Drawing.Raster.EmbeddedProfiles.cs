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
    [InlineData(OfficeImageExportFormat.Bmp, "icc-dci-p3-matrix.icc")]
    [InlineData(OfficeImageExportFormat.Gif, "icc-dci-p3-matrix.icc")]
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

    [Theory]
    [InlineData(OfficeImageExportFormat.Webp)]
    [InlineData(OfficeImageExportFormat.Gif)]
    public void EveryFrameOfAnAnimationUsesTheProfile(OfficeImageExportFormat format) {
        byte[] profile = Profile("icc-dci-p3-matrix.icc");
        var second = new OfficeRasterImage(Width, Height, OfficeColor.FromRgb(20, 180, 90));
        byte[] encoded = new OfficeRasterFrames(new[] { new OfficeRasterFrame(Picture(), TimeSpan.FromMilliseconds(100)), new OfficeRasterFrame(second, TimeSpan.FromMilliseconds(100)) })
            .ToBytes(format, new OfficeRasterEncodingOptions { Metadata = new OfficeImageMetadata { IccProfile = profile } });
        OfficeRasterFrames stored = OfficeRasterFrames.Load(encoded);

        Assert.True(OfficeRasterImageDecoder.TryDecodeFrames(encoded, out OfficeRasterFrames? frames));

        for (int index = 0; index < 2; index++) AssertClose(Converted(stored[index].Image, profile), frames![index].Image, 1);
    }

    // Colors that Chromium 156 shows. LittleCMS gives the same with a profile made from these numbers.
    [Theory]
    [InlineData(45455, null, "200,0,0 60,128,195 32,32,32")]
    [InlineData(47700, null, "200,0,0 60,128,195 32,32,32")]
    [InlineData(0, "31270,32900,64000,33000,21000,71000,15000,6000", "200,0,0 60,128,195 32,32,32")]
    [InlineData(55556, null, "210,0,0 77,146,206 43,43,43")]
    [InlineData(100000, null, "229,0,0 133,188,227 99,99,99")]
    [InlineData(45455, "31270,32900,64000,33000,21000,71000,15000,6000", "234,0,0 0,129,199 26,26,26")]
    [InlineData(45455, "34570,35850,64000,33000,30000,60000,15000,6000", "210,10,17 37,128,194 26,26,26")]
    public void PngGammaAndChromaticitiesAreAppliedLikeInABrowser(int gamma, string? chromaticities, string expected) {
        byte[] stored = { 200, 0, 0, 60, 128, 195, 32, 32, 32 };
        byte[] deep = stored.SelectMany(value => new[] { value, value }).ToArray();
        foreach (byte[] plain in new[] {
            OfficePngWriter.EncodeScanlines(3, 1, 8, 2, new byte[] { 0 }.Concat(stored).ToArray()),
            OfficePngWriter.EncodeScanlines(3, 1, 16, 2, new byte[] { 0 }.Concat(deep).ToArray())
        }) {
            byte[] png = WithCalibration(plain, gamma, chromaticities);
            Assert.True(OfficeRasterImageDecoder.TryDecode(png, null, out OfficeRasterImage? shown, out OfficeRasterDecodeInfo info));
            Assert.Null(info.ColorNote);
            Assert.Equal(expected, Colors(shown!));

            // A copy keeps the colors, whichever way it is written.
            OfficeRasterImage loaded = OfficeRasterImage.Load(png);
            Assert.Equal("200,0,0 60,128,195 32,32,32", Colors(loaded));
            Assert.True(OfficeRasterImageDecoder.TryDecode(loaded.ToBytes(OfficeImageExportFormat.Png), out OfficeRasterImage? copy));
            Assert.Equal(expected, Colors(copy!));
        }
    }

    [Fact]
    public void ResizingKeepsTheColorsOfAPngGammaAndABmpProfile() {
        var picture = new OfficeRasterImage(16, 16, OfficeColor.FromRgb(60, 128, 195));
        byte[] png = WithCalibration(OfficePngWriter.EncodeScanlines(16, 16, 8, 0, Enumerable.Range(0, 16 * 17).Select(index => (byte)(index % 17 == 0 ? 0 : 128)).ToArray()), 100000, null);
        byte[] bmp = picture.ToBytes(OfficeImageExportFormat.Bmp, new OfficeRasterEncodingOptions { Metadata = new OfficeImageMetadata { IccProfile = Profile("icc-dci-p3-matrix.icc") } });
        foreach (byte[] original in new[] { png, bmp, picture.ToBytes(OfficeImageExportFormat.Png) }) {
            OfficeImageOptimizationResult result = OfficeImageOptimizer.Optimize(original, new OfficeImageOptimizationRequest(8, 8) { MetadataPolicy = OfficeImageMetadataPolicy.Strip, OutputDpiX = 96, OutputDpiY = 96 });
            byte[] resized = result.Bytes;
            Assert.Empty(result.Metadata.Diagnostics);

            Assert.True(OfficeRasterImageDecoder.TryDecode(original, out OfficeRasterImage? before));
            Assert.True(OfficeRasterImageDecoder.TryDecode(resized, out OfficeRasterImage? after));
            Assert.Equal((8, 8), (after!.Width, after.Height));
            Assert.Equal(before!.GetPixel(4, 4), after.GetPixel(4, 4));
        }
    }

    [Fact]
    public void GammaOfAGrayPngGivesGrayColors() {
        byte[] png = WithCalibration(OfficePngWriter.EncodeScanlines(4, 1, 8, 0, new byte[] { 0, 16, 64, 128, 192 }), 55556, null);

        Assert.True(OfficeRasterImageDecoder.TryDecode(png, null, out OfficeRasterImage? shown, out OfficeRasterDecodeInfo info));

        Assert.Null(info.ColorNote);
        Assert.Equal("20,20,20 81,81,81 146,146,146 203,203,203", Colors(shown!));
    }

    [Fact]
    public void Jpeg2000ProfileIsAppliedToColorsAndInks() {
        // Eight pixels with four channels, written by OpenJPEG.
        byte[] inks = Convert.FromBase64String("/0//UQAyAAAAAAAIAAAAAQAAAAAAAAAAAAAACAAAAAEAAAAAAAAAAAAEBwEBBwEBBwEBBwEB/1IADAAAAAEBAAQEAAH/XAAEQED/ZAAlAAFDcmVhdGVkIGJ5IE9wZW5KUEVHIHZlcnNpb24gMi41LjT/kAAKAAAAAAA8AAH/k9+ASAYWS7XlCPVE19+AQA2/s6G6TN8f34BACkNZ2vWZ6N/fgEgI/xSyqrkAGr//2Q==");
        byte[] rgb = Profile("icc-dci-p3-matrix.icc");
        byte[] cmyk = Profile("littlecms-cmyk-lut.icc");

        Assert.True(OfficeRasterImageDecoder.TryDecode(Jp2(inks, 8, 1, 4, cmyk), null, out OfficeRasterImage? shown, out OfficeRasterDecodeInfo info));
        Assert.Null(info.ColorNote);
        // LittleCMS gives 255,255,255 0,176,240 237,39,144 255,242,21 55,53,53 127,160,187 181,83,85 152,142,139.
        byte[] reference = { 255, 255, 255, 0, 176, 240, 237, 39, 144, 255, 242, 21, 55, 53, 53, 127, 160, 187, 181, 83, 85, 152, 142, 139 };
        for (int index = 0; index < reference.Length; index++) Assert.InRange(shown!.PixelBuffer[index / 3 * 4 + index % 3] - reference[index], -2, 2);

        byte[] plain = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "TestAssets", "red-rgb.jp2"));
        OfficeRasterImage stored = OfficeRasterImage.Load(plain);
        byte[] tagged = Jp2(plain.Skip(Tag(plain, "jp2c") + 4).ToArray(), stored.Width, stored.Height, 3, rgb);
        Assert.True(OfficeRasterImageDecoder.TryDecode(tagged, null, out shown, out info));
        Assert.Null(info.ColorNote);
        AssertClose(Converted(stored, rgb), shown!, 1);
        Assert.Equal(rgb, OfficeRasterImage.Load(tagged).Metadata!.IccProfile);
    }

    [Fact]
    public void Jpeg2000ProfileOfAColorspaceFlaggedAsUnknownIsApplied() {
        // macOS and OpenJPEG write this flag.
        byte[] profile = Profile("icc-dci-p3-matrix.icc");
        byte[] plain = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "TestAssets", "red-rgb.jp2"));
        OfficeRasterImage stored = OfficeRasterImage.Load(plain);
        byte[] tagged = Jp2(plain.Skip(Tag(plain, "jp2c") + 4).ToArray(), stored.Width, stored.Height, 3, profile);
        tagged[Tag(tagged, "ihdr") + 4 + 12] = 1;

        Assert.True(OfficeRasterImageDecoder.TryDecode(tagged, null, out OfficeRasterImage? shown, out OfficeRasterDecodeInfo info));

        Assert.Null(info.ColorNote);
        AssertClose(Converted(stored, profile), shown!, 1);
    }

    private static byte[] Jp2(byte[] codestream, int width, int height, int channels, byte[] profile) =>
        Box("jP  ", new byte[] { 13, 10, 0x87, 10 }).Concat(Box("ftyp", Encoding.ASCII.GetBytes("jp2 \0\0\0\0jp2 ")))
            .Concat(Box("jp2h", Box("ihdr", Number(height).Concat(Number(width)).Concat(new byte[] { 0, (byte)channels, 7, 7, 0, 0 }).ToArray())
                .Concat(Box("colr", new byte[] { 2, 0, 0 }.Concat(profile).ToArray())).ToArray()))
            .Concat(Box("jp2c", codestream)).ToArray();

    private static byte[] Box(string type, byte[] content) => Number(content.Length + 8).Concat(Encoding.ASCII.GetBytes(type)).Concat(content).ToArray();

    private static byte[] WithCalibration(byte[] png, int gamma, string? chromaticities) {
        const int afterHeader = 33;
        IEnumerable<byte> chunks = Array.Empty<byte>();
        if (gamma > 0) chunks = chunks.Concat(Chunk("gAMA", Number(gamma)));
        if (chromaticities != null) chunks = chunks.Concat(Chunk("cHRM", chromaticities.Split(',').SelectMany(value => Number(int.Parse(value))).ToArray()));
        return png.Take(afterHeader).Concat(chunks).Concat(png.Skip(afterHeader)).ToArray();

        static byte[] Chunk(string type, byte[] content) {
            byte[] body = Encoding.ASCII.GetBytes(type).Concat(content).ToArray();
            return Number(content.Length).Concat(body).Concat(Number(unchecked((int)OfficeCrc32.Compute(body, 0, body.Length)))).ToArray();
        }
    }

    private static string Colors(OfficeRasterImage image) => string.Join(" ", Enumerable.Range(0, image.Width).Select(x => {
        OfficeColor color = image.GetPixel(x, 0);
        return $"{color.R},{color.G},{color.B}";
    }));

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
            Assert.True(OfficeSvgImageRenderer.TryGetNearestEmbeddedImage(contentType, encoded, new OfficeRasterImageFallbackCodec(null, diagnostics), default, out _, out _));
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

    private static byte[] Encode(OfficeImageExportFormat format, byte[] profile) {
        var metadata = new OfficeImageMetadata { IccProfile = profile };
        // Saving leaves out a CMYK profile, so a file with the wrong one is tagged afterwards.
        return OfficeIccPixelConverter.HasColorSpace(profile, "CMYK") ? OfficeImageMetadata.Apply(Picture().ToBytes(format), metadata)
            : Picture().ToBytes(format, new OfficeRasterEncodingOptions { Metadata = metadata });
    }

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
