using OfficeIMO.Drawing;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>Pictures with more than eight bits per channel: the lost depth is reported, and colors are converted before it is lost.</summary>
public sealed class DrawingDeepSourceTests {
    private const int Width = 64, Height = 4;

    public static TheoryData<string, int> Sources => new() {
        { "OfficeIMO.Drawing.Tests/TestAssets/TiffUnsigned16/rgb-extra-1-none-strip-chunky-le.tif", 16 },
        { "OfficeIMO.TestAssets/Documents/Html/Qualification/AvifFullHeaders/avif-main10-fullheader-420-full-alpha.avif", 10 },
        { "png", 16 },
        { "pgm", 12 }
    };

    [Theory]
    [MemberData(nameof(Sources))]
    public void SavingAnEditedPictureReportsTheDepthOfItsFile(string source, int bits) {
        byte[] bytes = source switch {
            "png" => OfficePngWriter.EncodeRgba64(Width, Height, Samples()),
            "pgm" => System.Text.Encoding.ASCII.GetBytes("P2 2 1 4095 0 4095"),
            _ => File.ReadAllBytes(Path.Combine(RepositoryTestPaths.Find(), "Sources", source))
        };
        using var output = new MemoryStream();

        OfficeConversionReport still = OfficeRasterImage.Load(bytes).Resize(2, 2).Clone().Save(output, OfficeImageExportFormat.Jpeg);
        OfficeConversionReport frames = OfficeRasterFrames.Load(bytes).Save(output, OfficeImageExportFormat.Tiff);

        foreach (OfficeConversionReport report in new[] { still, frames }) {
            OfficeDiagnostic finding = Assert.Single(report.Diagnostics);
            Assert.Equal(OfficeDiagnosticCodes.ContentApproximated, finding.Code);
            Assert.StartsWith("The picture has " + bits + " bits", finding.Message);
            Assert.True(report.HasLoss);
        }
    }

    [Fact]
    public void SavingAnEightBitPictureReportsNothing() {
        using var output = new MemoryStream();
        byte[] png = new OfficeRasterImage(4, 4, OfficeColor.FromRgb(20, 90, 200)).ToBytes(OfficeImageExportFormat.Png);
        Assert.Empty(OfficeRasterImage.Load(png).Save(output, OfficeImageExportFormat.Png).Diagnostics);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ProfileConvertsTheFullSamples(bool tiff) {
        byte[] profile = File.ReadAllBytes(Path.Combine(RepositoryTestPaths.Find(), "Sources", "OfficeIMO.Drawing.Tests", "TestAssets", "IccColorCorpus", "icc-dci-p3-matrix.icc"));
        ushort[] samples = Samples();
        Assert.True(OfficeIccColorProfile.TryCreate(profile, out OfficeIccColorProfile? parsed));

        Assert.True(OfficeRasterImageDecoder.TryDecode(tiff ? Tiff(samples, profile) : Png(samples, profile), null, out OfficeRasterImage? shown, out OfficeRasterDecodeInfo info));

        Assert.Null(info.ColorNote);
        var components = new double[3];
        int roundedFirst = 0;
        for (int pixel = 0; pixel < Width * Height; pixel++) {
            OfficeColor actual = shown!.GetPixel(pixel % Width, pixel / Width);
            for (int channel = 0; channel < 3; channel++) components[channel] = samples[pixel * 4 + channel] / 65535D;
            Assert.True(parsed!.TryConvert(components, out OfficeColor expected));
            Assert.InRange(Distance(expected, actual), 0, 1);
            for (int channel = 0; channel < 3; channel++) components[channel] = Math.Round(components[channel] * 255) / 255;
            Assert.True(parsed.TryConvert(components, out OfficeColor early));
            roundedFirst = Math.Max(roundedFirst, Distance(expected, early));
        }
        Assert.True(roundedFirst > 1, "The colors must differ when the samples are rounded before the conversion.");
    }

    private static int Distance(OfficeColor first, OfficeColor second) =>
        Math.Max(Math.Abs(first.R - second.R), Math.Max(Math.Abs(first.G - second.G), Math.Abs(first.B - second.B)));

    /// <summary>Saturated greens with little red and blue, where sRGB is steepest.</summary>
    private static ushort[] Samples() {
        var samples = new ushort[Width * Height * 4];
        for (int pixel = 0; pixel < Width * Height; pixel++) {
            samples[pixel * 4] = (ushort)(9000 + pixel * 61);
            samples[pixel * 4 + 1] = (ushort)(20000 + pixel * 97);
            samples[pixel * 4 + 2] = (ushort)(4000 + pixel * 53);
            samples[pixel * 4 + 3] = ushort.MaxValue;
        }
        return samples;
    }

    private static byte[] Png(ushort[] samples, byte[] profile) {
        const int afterHeader = 33;
        byte[] donor = new OfficeRasterImage(1, 1).ToBytes(OfficeImageExportFormat.Png, new OfficeRasterEncodingOptions { Metadata = new OfficeImageMetadata { IccProfile = profile } });
        byte[] deep = OfficePngWriter.EncodeRgba64(Width, Height, samples);
        return deep.Take(afterHeader).Concat(Chunks(donor, "iCCP")).Concat(Chunks(deep, "IDAT")).Concat(Chunks(deep, "IEND")).ToArray();
    }

    private static IEnumerable<byte> Chunks(byte[] png, string name) {
        for (int offset = 8; offset < png.Length;) {
            int length = 12 + (png[offset] << 24 | png[offset + 1] << 16 | png[offset + 2] << 8 | png[offset + 3]);
            if (System.Text.Encoding.ASCII.GetString(png, offset + 4, 4) == name)
                for (int index = 0; index < length; index++) yield return png[offset + index];
            offset += length;
        }
    }

    /// <summary>One uncompressed little-endian strip of 16-bit RGB with an ICC profile.</summary>
    private static byte[] Tiff(ushort[] samples, byte[] profile) {
        const int entries = 10, bits = 8 + 2 + entries * 12 + 4, pixels = bits + 6;
        int pixelBytes = Width * Height * 6;
        using var output = new MemoryStream();
        using var writer = new BinaryWriter(output);
        writer.Write(new byte[] { (byte)'I', (byte)'I', 42, 0, 8, 0, 0, 0 });
        writer.Write((ushort)entries);
        Entry(256, 4, 1, Width); Entry(257, 4, 1, Height); Entry(258, 3, 3, bits); Entry(259, 3, 1, 1); Entry(262, 3, 1, 2);
        Entry(273, 4, 1, pixels); Entry(277, 3, 1, 3); Entry(278, 4, 1, Height); Entry(279, 4, 1, pixelBytes);
        Entry(34675, 7, profile.Length, pixels + pixelBytes);
        writer.Write(0);
        for (int channel = 0; channel < 3; channel++) writer.Write((ushort)16);
        for (int index = 0; index < samples.Length; index++) if (index % 4 != 3) writer.Write(samples[index]);
        writer.Write(profile);
        return output.ToArray();

        void Entry(int tag, int type, int count, int value) {
            writer.Write((ushort)tag); writer.Write((ushort)type); writer.Write(count); writer.Write(value);
        }
    }
}
