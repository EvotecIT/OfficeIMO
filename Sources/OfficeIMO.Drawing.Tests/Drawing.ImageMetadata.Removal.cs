using System.Text;
using OfficeIMO.Drawing;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class ImageMetadataRemovalTests {
    private const string Secret = "private-location";
    private static readonly OfficeRasterImage Picture = new(8, 8, OfficeColor.SteelBlue);

    public static TheoryData<string> Carriers => new() {
        "jpeg-iptc", "jpeg-unknown-segment", "jpeg-thumbnail",
        "png-unknown-chunk", "webp-unknown-chunk",
        "tiff-artist", "tiff-iptc", "tiff-private", "bigtiff-artist",
        "gif-application"
    };

    [Theory]
    [MemberData(nameof(Carriers))]
    public void MetadataNeverSurvivesARequestToRemoveIt(string carrier) {
        byte[] encoded = Create(carrier, out OfficeImageFormat output);
        Assert.True(Holds(encoded));

        foreach (OfficeImageMetadataPolicy policy in new[] { OfficeImageMetadataPolicy.Strip, OfficeImageMetadataPolicy.SelectiveCopy }) {
            OfficeImageOptimizationRequest request = Request(output, policy);
            OfficeImageOptimizationResult result = OfficeImageOptimizer.Optimize(encoded, request);

            Assert.Equal(OfficeImageOptimizationStatus.Optimized, result.Status);
            Assert.False(Holds(result.Bytes));
            Assert.NotEqual(OfficeImageMetadataKinds.None, result.Metadata.Stripped);
            Assert.Equal(OfficeImageOptimizationStatus.AlreadySuitable, OfficeImageOptimizer.Optimize(result.Bytes, request).Status);
        }

        // Keeping everything needs no rewrite.
        Assert.False(OfficeImageOptimizer.Optimize(encoded, Request(output, OfficeImageMetadataPolicy.Preserve)).Changed);
    }

    [Theory]
    [InlineData("jpeg-appended", OfficeImageOptimizationStatus.DecodeFailed)]
    [InlineData("gif-text", OfficeImageOptimizationStatus.DecodeFailed)]
    [InlineData("gif-appended", OfficeImageOptimizationStatus.DecodeFailed)]
    [InlineData("heic-exif", OfficeImageOptimizationStatus.UnsupportedFormat)]
    public void RefusedFilesReportTheMetadataTheyStillHold(string carrier, OfficeImageOptimizationStatus expected) {
        byte[] encoded = Create(carrier, out OfficeImageFormat output);

        OfficeImageOptimizationResult result = OfficeImageOptimizer.Optimize(encoded, Request(output, OfficeImageMetadataPolicy.Strip));

        Assert.Equal(expected, result.Status);
        Assert.False(result.Metadata.PolicyApplied);
        Assert.Equal(OfficeImageMetadataKinds.Exif, result.Metadata.SourceKinds & OfficeImageMetadataKinds.Exif);
    }

    private static OfficeImageOptimizationRequest Request(OfficeImageFormat output, OfficeImageMetadataPolicy policy) => new(8, 8) {
        OutputFormat = output, MetadataPolicy = policy, MetadataSelection = OfficeImageMetadataKinds.Resolution
    };

    private static bool Holds(byte[] bytes) => bytes.AsSpan().IndexOf(Encoding.ASCII.GetBytes(Secret)) >= 0;

    private static byte[] Create(string carrier, out OfficeImageFormat output) {
        byte[] secret = Encoding.ASCII.GetBytes(Secret);
        output = carrier.StartsWith("jpeg", StringComparison.Ordinal) ? OfficeImageFormat.Jpeg
            : carrier.StartsWith("webp", StringComparison.Ordinal) ? OfficeImageFormat.Webp
            : carrier.Contains("tiff") ? OfficeImageFormat.Tiff : OfficeImageFormat.Png;
        switch (carrier) {
            case "jpeg-iptc":
                return InsertSegment(Clean(output), 0xED, Join(Encoding.ASCII.GetBytes("Photoshop 3.0\08BIM\u0004\u0004\0\0\0\0"), [0, (byte)secret.Length], secret));
            case "jpeg-unknown-segment": return InsertSegment(Clean(output), 0xEB, secret);
            case "jpeg-thumbnail": return InsertSegment(Clean(output), 0xE0, Join(Encoding.ASCII.GetBytes("JFXX\0\u0010"), secret));
            case "jpeg-appended": return Join(Clean(output), secret);
            case "png-unknown-chunk": {
                byte[] png = Clean(output), chunk = Join(Encoding.ASCII.GetBytes("prVt"), secret);
                return Join(Part(png, 0, 33), BigEndian(secret.Length), chunk, BigEndian((int)Crc(chunk)), Part(png, 33, png.Length));
            }
            case "webp-unknown-chunk": {
                byte[] webp = Clean(output), image = Part(webp, 12, webp.Length);
                Assert.Equal("VP8L", Encoding.ASCII.GetString(image, 0, 4));
                byte[] body = Join(Encoding.ASCII.GetBytes("WEBPVP8X"), BitConverter.GetBytes(10), [0, 0, 0, 0, 7, 0, 0, 7, 0, 0], image,
                    Encoding.ASCII.GetBytes("PRIV"), BitConverter.GetBytes(secret.Length), secret);
                return Join(Encoding.ASCII.GetBytes("RIFF"), BitConverter.GetBytes(body.Length), body);
            }
            case "tiff-artist": return Tiff(315, big: false);
            case "tiff-iptc": return Tiff(33723, big: false);
            case "tiff-private": return Tiff(65000, big: false);
            case "bigtiff-artist": return Tiff(315, big: true);
            case "heic-exif": return File.ReadAllBytes(Path.Combine(RepositoryTestPaths.Find(), "Sources", "OfficeIMO.TestAssets", "Images", "Heic", "orientation-6.heic"));
            default:
                byte[] gif = Clean(OfficeImageFormat.Gif);
                if (carrier == "gif-appended") return Join(gif, secret);
                byte[] extension = carrier == "gif-application"
                    ? Join([0x21, 0xFF, 11], Encoding.ASCII.GetBytes("PRIVATE 1.0"), [(byte)secret.Length], secret, [0])
                    : Join([0x21, 0x01, 12], new byte[12], [(byte)secret.Length], secret, [0]);
                return Join(Part(gif, 0, gif.Length - 1), extension, [0x3B]);
        }
    }

    /// <summary>An 8 by 8 gray picture with one extra ASCII tag.</summary>
    private static byte[] Tiff(ushort tag, bool big) {
        byte[] secret = Encoding.ASCII.GetBytes(Secret + "\0");
        var tags = new List<(ushort Id, ushort Type, int Count, long Value)> {
            (256, 3, 1, 8), (257, 3, 1, 8), (258, 3, 1, 8), (259, 3, 1, 1), (262, 3, 1, 1), (273, 4, 1, 0), (277, 3, 1, 1), (278, 3, 1, 8), (279, 4, 1, 64),
            (tag, 2, secret.Length, 0)
        };
        tags.Sort((left, right) => left.Id.CompareTo(right.Id));
        int header = big ? 16 : 8, end = header + (big ? 8 + tags.Count * 20 + 8 : 2 + tags.Count * 12 + 4);
        using var stream = new MemoryStream();
        using var writer = new BinaryWriter(stream);
        writer.Write((byte)'I'); writer.Write((byte)'I');
        if (big) { writer.Write((ushort)43); writer.Write((ushort)8); writer.Write((ushort)0); writer.Write(16L); writer.Write((long)tags.Count); }
        else { writer.Write((ushort)42); writer.Write(8); writer.Write((ushort)tags.Count); }
        foreach ((ushort id, ushort type, int count, long value) in tags) {
            long field = id == 273 ? end : id == tag ? end + 64 : value;
            writer.Write(id); writer.Write(type);
            if (big) { writer.Write((long)count); writer.Write(field); } else { writer.Write(count); writer.Write((int)field); }
        }
        if (big) writer.Write(0L); else writer.Write(0);
        writer.Write(new byte[64]);
        writer.Write(secret);
        return stream.ToArray();
    }

    private static byte[] Clean(OfficeImageFormat format) => format == OfficeImageFormat.Gif
        ? Picture.ToBytes(OfficeImageExportFormat.Gif)
        : OfficeImageOptimizer.Optimize(Picture.ToBytes(OfficeImageExportFormat.Png), new OfficeImageOptimizationRequest(8, 8) {
            OutputFormat = format, MetadataPolicy = OfficeImageMetadataPolicy.Strip, KeepOriginalWhenNotSmaller = false
        }).Bytes;

    private static byte[] InsertSegment(byte[] jpeg, byte marker, byte[] payload) =>
        Join(Part(jpeg, 0, 2), [0xFF, marker, (byte)((payload.Length + 2) >> 8), (byte)(payload.Length + 2)], payload, Part(jpeg, 2, jpeg.Length));

    private static byte[] BigEndian(int value) => [(byte)(value >> 24), (byte)(value >> 16), (byte)(value >> 8), (byte)value];

    private static uint Crc(byte[] bytes) {
        uint crc = uint.MaxValue;
        foreach (byte value in bytes) {
            crc ^= value;
            for (int bit = 0; bit < 8; bit++) crc = (crc & 1) != 0 ? crc >> 1 ^ 0xEDB88320U : crc >> 1;
        }
        return ~crc;
    }

    private static byte[] Part(byte[] bytes, int start, int end) => bytes.Skip(start).Take(end - start).ToArray();

    private static byte[] Join(params byte[][] parts) => parts.SelectMany(part => part).ToArray();
}
