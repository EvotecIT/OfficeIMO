using System.Text;
using OfficeIMO.Drawing;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class ImageMetadataRemovalTests {
    private const string Secret = "private-location";
    private static readonly OfficeRasterImage Picture = new(8, 8, OfficeColor.SteelBlue);

    public static TheoryData<string> Carriers => new() {
        "jpeg-iptc", "jpeg-unknown-segment", "jpeg-thumbnail", "jpeg-appended", "jpeg-pictures-and-video",
        "png-unknown-chunk", "png-appended", "webp-unknown-chunk",
        "tiff-artist", "tiff-iptc", "tiff-private", "bigtiff-artist",
        "gif-application", "gif-appended"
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
            Assert.Equal(carrier.EndsWith("appended", StringComparison.Ordinal) || carrier.EndsWith("video", StringComparison.Ordinal),
                result.Metadata.Diagnostics.Any(note => note.Code == "IMAGE_APPENDED_DATA_REMOVED"));
            Assert.Equal(OfficeImageOptimizationStatus.AlreadySuitable, OfficeImageOptimizer.Optimize(result.Bytes, request).Status);
        }

        // Keeping everything never rewrites the file.
        OfficeImageOptimizationResult kept = OfficeImageOptimizer.Optimize(encoded, Request(output, OfficeImageMetadataPolicy.Preserve));
        Assert.Equal(encoded, kept.Bytes);
        Assert.Empty(kept.Metadata.Diagnostics);
    }

    [Fact]
    public void RemovingMetadataKeepsHowThePictureLooksForEveryConversion() {
        OfficeImageFormat[] formats = [OfficeImageFormat.Jpeg, OfficeImageFormat.Png, OfficeImageFormat.Tiff, OfficeImageFormat.Webp];
        OfficeImageMetadataKinds[] selections = [
            OfficeImageMetadataKinds.None, OfficeImageMetadataKinds.Orientation, OfficeImageMetadataKinds.Icc, OfficeImageMetadataKinds.Orientation | OfficeImageMetadataKinds.Icc
        ];
        foreach (OfficeImageFormat source in formats) {
            byte[] encoded = RotatedWideColor(source, ColorProfile());
            (int width, int height, OfficeColor color) = Look(encoded);
            Assert.Equal((8, 16), (width, height));
            Assert.True(Math.Abs(color.R - 200) > 5); // the profile matters for this color
            foreach (OfficeImageFormat output in formats) foreach (OfficeImageMetadataKinds selection in selections) {
                OfficeImageOptimizationResult result = OfficeImageOptimizer.Optimize(encoded, new OfficeImageOptimizationRequest(16, 16) {
                    OutputFormat = output, MetadataPolicy = OfficeImageMetadataPolicy.SelectiveCopy, MetadataSelection = selection, JpegQuality = 100
                });

                string conversion = $"{source} to {output} keeping {selection}";
                (int resultWidth, int resultHeight, OfficeColor resultColor) = Look(result.Bytes);
                Assert.True(result.Changed, conversion);
                Assert.True((resultWidth, resultHeight) == (width, height), conversion);
                Assert.True(Math.Abs(resultColor.R - color.R) + Math.Abs(resultColor.G - color.G) + Math.Abs(resultColor.B - color.B) <= 8, conversion + ": " + resultColor);
                Assert.True((result.Metadata.Lost & OfficeImageMetadataKinds.Orientation) == 0, conversion);
                Assert.True((selection & OfficeImageMetadataKinds.Icc) != 0 || OfficeImageMetadata.Read(result.Bytes).IccProfile == null, conversion);
            }
        }
    }

    [Fact]
    public void FileNamedPngWithAppendedDataReportsItsRealSize() {
        OfficeImageOptimizationResult result = OfficeImageOptimizer.Optimize(Create("png-appended", out _), Request(OfficeImageFormat.Png, OfficeImageMetadataPolicy.Strip), "photo.png");

        Assert.Equal(OfficeImageOptimizationStatus.Optimized, result.Status);
        Assert.Equal((8, 8), (result.Original.Width, result.Original.Height));
    }

    [Fact]
    public void AppendedDataDoesNotChangeTheDensityOfThePicture() {
        byte[] png = OfficeRasterImageEncoder.Encode(new OfficeRasterImage(8, 8, OfficeColor.White), OfficeImageExportFormat.Png,
            new OfficeRasterEncodingOptions { Resolution = new OfficeImageResolution(300, 300), WriteResolutionMetadata = true });
        byte[] other = Join(Encoding.ASCII.GetBytes("pHYs"), BigEndian(1000), BigEndian(1000), [1]);

        OfficeImageOptimizationResult result = OfficeImageOptimizer.Optimize(Join(png, BigEndian(9), other, BigEndian((int)Crc(other))), new OfficeImageOptimizationRequest(8, 8) {
            MetadataPolicy = OfficeImageMetadataPolicy.SelectiveCopy, MetadataSelection = OfficeImageMetadataKinds.Resolution
        });

        Assert.Equal(OfficeImageOptimizationStatus.Optimized, result.Status);
        Assert.Equal(300, result.Final.DpiX, 0);
    }

    [Theory]
    [InlineData(7, 5)]
    [InlineData(1, 9)]
    [InlineData(6, 6)]
    public void TurningAPictureInItsOwnBufferMovesEveryPixel(int width, int height) {
        for (int orientation = 1; orientation <= 8; orientation++) {
            var image = new OfficeRasterImage(width, height);
            for (int y = 0; y < height; y++) for (int x = 0; x < width; x++) image.SetPixel(x, y, OfficeColor.FromRgb((byte)x, (byte)y, 7));
            OfficeRasterImage expected = OfficeRasterTransforms.AutoOrient(image, orientation);

            OfficeRasterImage actual = OfficeRasterOrientation.ApplyInPlace(image, (OfficeImageOrientation)orientation, default);

            Assert.Equal((expected.Width, expected.Height), (actual.Width, actual.Height));
            Assert.Equal(expected.PixelBuffer, actual.PixelBuffer);
        }
    }

    [Fact]
    public void LargeRotatedPhotoIsTurnedOrReturnedWithAReason() {
        var metadata = new OfficeImageMetadata();
        metadata.SetExifValue(OfficeExifTag.Orientation, (ushort)6);
        byte[] encoded = OfficeImageMetadata.Apply(new OfficeRasterImage(8000, 4500, OfficeColor.White).ToBytes(OfficeImageExportFormat.Png), metadata);
        var request = new OfficeImageOptimizationRequest(8000, 8000) { OutputFormat = OfficeImageFormat.Png, MetadataPolicy = OfficeImageMetadataPolicy.Strip };

        OfficeImageOptimizationResult turned = OfficeImageOptimizer.Optimize(encoded, request);
        request.OutputFormat = OfficeImageFormat.Jpeg; // the encoder accepts fewer pixels
        OfficeImageOptimizationResult refused = OfficeImageOptimizer.Optimize(encoded, request);

        Assert.Equal((4500, 8000), (turned.Final.Width, turned.Final.Height));
        Assert.Equal(encoded, refused.Bytes);
        Assert.False(refused.Metadata.PolicyApplied);
        Assert.Contains(refused.Metadata.Diagnostics, note => note.Code == "IMAGE_TOO_LARGE_TO_REWRITE");
    }

    [Theory]
    [InlineData(OfficeImageFormat.Webp, 16384)]
    [InlineData(OfficeImageFormat.Jpeg, 65535)]
    public void PictureLongerThanTheOutputFormatAllowsIsReturnedWithAReason(OfficeImageFormat output, int limit) {
        var request = new OfficeImageOptimizationRequest(limit + 1, limit + 1) { OutputFormat = output, MetadataPolicy = OfficeImageMetadataPolicy.Strip };
        byte[] tooLong = new OfficeRasterImage(1, limit + 1, OfficeColor.White).ToBytes(OfficeImageExportFormat.Png);

        OfficeImageOptimizationResult longest = OfficeImageOptimizer.Optimize(new OfficeRasterImage(1, limit, OfficeColor.White).ToBytes(OfficeImageExportFormat.Png), request);
        OfficeImageOptimizationResult refused = OfficeImageOptimizer.Optimize(tooLong, request);

        Assert.Equal((OfficeImageOptimizationStatus.Optimized, limit), (longest.Status, longest.Final.Height));
        Assert.Equal(tooLong, refused.Bytes);
        Assert.False(refused.Metadata.PolicyApplied);
        Assert.Contains(refused.Metadata.Diagnostics, note => note.Code == "IMAGE_TOO_LARGE_TO_REWRITE");
    }

    [Theory]
    [InlineData(0, 32)]
    [InlineData(32, 0)] // the red curve differs from sRGB only in its dark levels
    public void ColorProfileCloseToSrgbIsStillApplied(int blackLevels, int expectedRed) {
        byte[] encoded = Join(OfficeImageMetadata.Apply(new OfficeRasterImage(8, 8, OfficeColor.FromRgb(32, 0, 0)).ToBytes(OfficeImageExportFormat.Png),
            new OfficeImageMetadata { IccProfile = SrgbProfile(blackLevels) }), Encoding.ASCII.GetBytes(Secret));

        OfficeImageOptimizationResult result = OfficeImageOptimizer.Optimize(encoded, Request(OfficeImageFormat.Png, OfficeImageMetadataPolicy.Strip));

        Assert.Equal(OfficeImageOptimizationStatus.Optimized, result.Status);
        Assert.Equal(OfficeColor.FromRgb((byte)expectedRed, 0, 0), OfficeRasterImage.Load(result.Bytes).GetPixel(4, 4));
    }

    private static byte[] SrgbProfile(int blackLevels) {
        byte[] profile = ColorProfile();
        int end = profile.Length;
        double[] columns = [0.4360747, 0.2225045, 0.0139322, 0.3850649, 0.7168786, 0.0971045, 0.1430804, 0.0606169, 0.7141733];
        for (int index = 0; index < 9; index++) BigEndian((int)Math.Round(columns[index] * 65536)).CopyTo(profile, 524 + index / 3 * 20 + 8 + index % 3 * 4);
        byte[] result = Join(profile, Curve(blackLevels), Curve(0));
        BigEndian(result.Length).CopyTo(result, 0);
        for (int channel = 0; channel < 3; channel++) { // the rTRC, gTRC and bTRC entries follow four other tags
            BigEndian(channel == 0 ? end : end + 524).CopyTo(result, 132 + (4 + channel) * 12 + 4);
            BigEndian(524).CopyTo(result, 132 + (4 + channel) * 12 + 8);
        }
        return result;

        static byte[] Curve(int blackLevels) => Join(Encoding.ASCII.GetBytes("curv"), BigEndian(0), BigEndian(256), Enumerable.Range(0, 256).SelectMany(level => {
            double value = level / 255D;
            int linear = level <= blackLevels ? 0 : (int)Math.Round(65535 * (value <= 0.04045 ? value / 12.92 : Math.Pow((value + 0.055) / 1.055, 2.4)));
            return new[] { (byte)(linear >> 8), (byte)linear };
        }).ToArray());
    }

    [Fact]
    public void OversizedColorProfileIsRemovedWithAWarning() {
        byte[] profile = ColorProfile();
        Array.Resize(ref profile, 17 * 1024 * 1024);
        BigEndian(profile.Length).CopyTo(profile, 0);
        uint a = 1, b = 0;
        foreach (byte value in profile) { a = (a + value) % 65521; b = (b + a) % 65521; }
        using var compressed = new MemoryStream();
        using (var deflate = new System.IO.Compression.DeflateStream(compressed, System.IO.Compression.CompressionLevel.Optimal, leaveOpen: true)) deflate.Write(profile, 0, profile.Length);
        byte[] png = Clean(OfficeImageFormat.Png), chunk = Join(Encoding.ASCII.GetBytes("iCCPlarge\0\0"), [0x78, 0x9C], compressed.ToArray(), BigEndian((int)(b << 16 | a)));
        Assert.Equal("sRGB", Encoding.ASCII.GetString(png, 37, 4)); // a PNG has either this chunk or a profile
        byte[] encoded = Join(Part(png, 0, 33), BigEndian(chunk.Length - 4), chunk, BigEndian((int)Crc(chunk)), Part(png, 46, png.Length));

        OfficeImageOptimizationResult result = OfficeImageOptimizer.Optimize(encoded, Request(OfficeImageFormat.Png, OfficeImageMetadataPolicy.Strip));

        Assert.Equal(OfficeImageOptimizationStatus.Optimized, result.Status);
        Assert.True(result.Bytes.Length < encoded.Length);
        Assert.Contains(result.Metadata.Diagnostics, note => note.Code == "IMAGE_COLOR_PROFILE_NOT_APPLIED");
    }

    private static byte[] ColorProfile() =>
        File.ReadAllBytes(Path.Combine(RepositoryTestPaths.Find(), "Sources", "OfficeIMO.Drawing.Tests", "TestAssets", "IccColorCorpus", "icc-dci-p3-matrix.icc"));

    private static byte[] RotatedWideColor(OfficeImageFormat format, byte[] profile) {
        var metadata = new OfficeImageMetadata { IccProfile = profile };
        metadata.SetExifValue(OfficeExifTag.Orientation, (ushort)6);
        metadata.SetExifValue(OfficeExifTag.Software, Secret);
        byte[] encoded = OfficeImageMetadata.Apply(new OfficeRasterImage(16, 8, OfficeColor.FromRgb(200, 80, 40)).ToBytes(format switch {
            OfficeImageFormat.Jpeg => OfficeImageExportFormat.Jpeg,
            OfficeImageFormat.Png => OfficeImageExportFormat.Png,
            OfficeImageFormat.Tiff => OfficeImageExportFormat.Tiff,
            _ => OfficeImageExportFormat.Webp
        }), metadata);
        return format is OfficeImageFormat.Jpeg or OfficeImageFormat.Png ? Join(encoded, Encoding.ASCII.GetBytes(Secret)) : encoded;
    }

    /// <summary>Shows a file as a viewer would: turned by its rotation tag and with its color profile applied.</summary>
    private static (int Width, int Height, OfficeColor Color) Look(byte[] encoded) {
        byte[] secret = Encoding.ASCII.GetBytes(Secret);
        if (encoded.AsSpan(encoded.Length - secret.Length).SequenceEqual(secret)) encoded = Part(encoded, 0, encoded.Length - secret.Length);
        OfficeRasterImage image = OfficeRasterImage.Load(encoded);
        OfficeImageMetadata metadata = OfficeImageMetadata.Read(encoded);
        if (image.Width == 16 && metadata.GetExifValue(OfficeExifTag.Orientation)?.Value is ushort orientation) image = image.Orient((OfficeImageOrientation)orientation);
        OfficeColor color = image.GetPixel(image.Width / 2, image.Height / 2);
        if (metadata.IccProfile != null) {
            Assert.Equal(OfficeIccRasterConversionStatus.Converted,
                OfficeIccRasterConverter.TryConvertToSrgb([color.R, color.G, color.B], 1, 1, metadata.IccProfile, null, out OfficeRasterImage? converted));
            color = converted!.GetPixel(0, 0);
        }
        return (image.Width, image.Height, color);
    }

    [Theory]
    [InlineData("gif-text", OfficeImageOptimizationStatus.DecodeFailed)]
    [InlineData("gif-frames-appended", OfficeImageOptimizationStatus.DecodeFailed)]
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
            case "jpeg-pictures-and-video": return PicturesAndVideo(Clean(output), secret);
            case "png-unknown-chunk": {
                byte[] png = Clean(output), chunk = Join(Encoding.ASCII.GetBytes("prVt"), secret);
                return Join(Part(png, 0, 33), BigEndian(secret.Length), chunk, BigEndian((int)Crc(chunk)), Part(png, 33, png.Length));
            }
            case "png-appended": return Join(Clean(output), secret);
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
                if (carrier == "gif-frames-appended") return Join(Part(gif, 0, gif.Length - 1), Part(gif, 13 + (gif[10] >= 128 ? 3 << (gif[10] & 7) + 1 : 0), gif.Length), secret);
                byte[] extension = carrier == "gif-application"
                    ? Join([0x21, 0xFF, 11], Encoding.ASCII.GetBytes("PRIVATE 1.0"), [(byte)secret.Length], secret, [0])
                    : Join([0x21, 0x01, 12], new byte[12], [(byte)secret.Length], secret, [0]);
                return Join(Part(gif, 0, gif.Length - 1), extension, [0x3B]);
        }
    }

    /// <summary>A phone photo: an index of two pictures, the second picture, and a video that the index does not mention.</summary>
    private static byte[] PicturesAndVideo(byte[] jpeg, byte[] video) {
        byte[] Index(int primaryLength) {
            using var stream = new MemoryStream();
            using var writer = new BinaryWriter(stream);
            writer.Write(Encoding.ASCII.GetBytes("MPF\0II*\0")); writer.Write(8); writer.Write((ushort)3);
            writer.Write((ushort)0xB000); writer.Write((ushort)7); writer.Write(4); writer.Write(Encoding.ASCII.GetBytes("0100"));
            writer.Write((ushort)0xB001); writer.Write((ushort)4); writer.Write(1); writer.Write(2);
            writer.Write((ushort)0xB002); writer.Write((ushort)7); writer.Write(32); writer.Write(50); writer.Write(0);
            writer.Write(0x20030000); writer.Write(primaryLength); writer.Write(0); writer.Write(0);
            writer.Write(0); writer.Write(jpeg.Length); writer.Write(primaryLength - 10); writer.Write(0);
            return stream.ToArray();
        }
        byte[] primary = InsertSegment(jpeg, 0xE2, Index(jpeg.Length + 4 + 86));
        Assert.Equal(jpeg.Length + 4 + 86, primary.Length);
        Assert.True(OfficeRasterImage.TryLoad(Join(primary, jpeg), out _)); // valid without the video
        return Join(primary, jpeg, video);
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
