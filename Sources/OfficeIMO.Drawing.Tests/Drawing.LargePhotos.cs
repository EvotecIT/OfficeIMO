using System.Text;
using OfficeIMO.Drawing;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>Photos close to the memory limit take routes that need less memory. Small pictures take them when most of the limit is in use.</summary>
public sealed class LargePhotoTests {
    // 598 by 398 pixels, 4:2:2, with a restart marker every seven groups of blocks.
    private const string RestartMarkers = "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";

    [Theory]
    [InlineData(OfficeJpegSubsampling.Y444, false, false)]
    [InlineData(OfficeJpegSubsampling.Y422, false, false)]
    [InlineData(OfficeJpegSubsampling.Y420, false, false)]
    [InlineData(OfficeJpegSubsampling.Y444, false, true)]
    [InlineData(OfficeJpegSubsampling.Y420, true, false)]
    [InlineData(OfficeJpegSubsampling.Y444, true, true)]
    public void JpegHasTheSamePixelsWhenItsPlanesDoNotFit(OfficeJpegSubsampling subsampling, bool progressive, bool gray) {
        byte[] jpeg = Photo(805, 599, gray).ToBytes(OfficeImageExportFormat.Jpeg, new OfficeRasterEncodingOptions {
            Jpeg = new OfficeJpegEncodeOptions { Quality = 80, Subsampling = subsampling, Progressive = progressive }
        });
        for (ushort orientation = 1; orientation <= 8; orientation++) {
            var metadata = new OfficeImageMetadata();
            metadata.SetExifValue(OfficeExifTag.Orientation, orientation);
            AssertSamePixelsWithLittleMemory(OfficeImageMetadata.Apply(jpeg, metadata), 805 * 599,
                // Progressive files keep a 16-bit coefficient next to each sample; 4:2:0 has half as many color samples.
                (gray || subsampling == OfficeJpegSubsampling.Y420 ? 1 : 3) * (progressive ? 3 : 1));
        }
    }

    [Fact]
    public void JpegWithRestartMarkersHasTheSamePixelsWhenItsPlanesDoNotFit() =>
        AssertSamePixelsWithLittleMemory(Convert.FromBase64String(RestartMarkers), 598 * 398, 2);

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void DamagedJpegFailsOrDecodesAlikeWithLittleMemory(bool progressive) {
        byte[] jpeg = Photo(405, 299, gray: false).ToBytes(OfficeImageExportFormat.Jpeg, new OfficeRasterEncodingOptions {
            Jpeg = new OfficeJpegEncodeOptions { Quality = 80, Subsampling = OfficeJpegSubsampling.Y420, Progressive = progressive }
        });
        long retained = LargestRetainedBytes(jpeg);
        for (int position = jpeg.Length / 3; position < jpeg.Length - 2; position += jpeg.Length / 23) {
            byte[] damaged = (byte[])jpeg.Clone();
            damaged[position] ^= 0x5A;
            bool expected = OfficeJpegCodec.TryDecode(damaged, default, 0L, out OfficeRasterImage? normal);
            Assert.Equal(expected, OfficeJpegCodec.TryDecode(damaged, default, retained, out OfficeRasterImage? low));
            if (expected) Assert.Equal(normal!.PixelBuffer, low!.PixelBuffer);
        }
    }

    [Theory]
    [InlineData(OfficeJpegSubsampling.Y444, false)]
    [InlineData(OfficeJpegSubsampling.Y420, false)]
    [InlineData(OfficeJpegSubsampling.Y444, true)]
    public void JpegIsWrittenTheSameWhenItsCoefficientsDoNotFit(OfficeJpegSubsampling subsampling, bool gray) {
        OfficeRasterImage photo = Photo(405, 299, gray);
        var options = new OfficeJpegEncodeOptions { Quality = 80, Subsampling = subsampling };
        byte[] expected = OfficeJpegWriter.WriteRgba(photo.Width, photo.Height, photo.PixelBuffer, photo.Width * 4, options);
        // Leaves room for the pixels and the file, but not for one 16-bit coefficient per sample.
        long room = photo.PixelBuffer.LongLength + 5L * expected.Length + 256L * 1024L;
        using var output = new MemoryStream();
        using var stream = new WriteOnlyStream(output);

        OfficeJpegWriter.WriteRgba(stream, photo.Width, photo.Height, photo.PixelBuffer, photo.Width * 4,
            options.WithAdditionalRetainedManagedBytes(OfficeRasterGuards.MaxDecodedBytes - room));

        Assert.Equal(expected, output.ToArray());
    }

    [Theory]
    [InlineData(OfficePngCompression.Optimal)]
    [InlineData(OfficePngCompression.Stored)]
    public void PngHasTheSamePixelsWhenItsRowsDoNotFit(OfficePngCompression compression) {
        OfficeRasterImage photo = Photo(405, 299, gray: false);
        byte[] png = OfficePngWriter.Encode(photo, compression);
        // Leaves room for the file and the pixels, but not for the inflated rows as well.
        long retained = OfficeRasterGuards.MaxDecodedBytes - png.LongLength - photo.PixelBuffer.LongLength - 128L * 1024L;

        Assert.True(OfficePngReader.TryDecode(png, default, retained, out OfficeRasterImage? low));
        Assert.Equal(photo.PixelBuffer, low!.PixelBuffer);
        Assert.False(OfficePngReader.TryDecode(png, default, retained + 128L * 1024L, out _));
    }

    [Theory]
    [InlineData("split", true)]
    [InlineData("header", false)]
    [InlineData("trailing", false)]
    [InlineData("checksum", false)]
    public void PngDataIsCheckedAlikeWithLittleMemory(string change, bool valid) {
        OfficeRasterImage photo = Photo(405, 299, gray: false);
        byte[] png = OfficePngWriter.Encode(photo, OfficePngCompression.Optimal), data = Array.Empty<byte>();
        int first = -1, end = 8;
        while (Encoding.ASCII.GetString(png, end + 4, 4) is string type && type != "IEND") {
            int length = png[end] << 24 | png[end + 1] << 16 | png[end + 2] << 8 | png[end + 3];
            if (type == "IDAT") {
                if (first < 0) first = end;
                data = Join(data, png.AsSpan(end + 8, length).ToArray());
            }
            end += 12 + length;
        }
        if (change == "header") data[1] ^= 1;
        if (change == "checksum") data[data.Length - 1] ^= 1;
        if (change == "trailing") data = data.Take(data.Length - 4).Append((byte)0).Concat(data.Skip(data.Length - 4)).ToArray();
        // One byte per chunk at both ends also splits the header and the checksum.
        IEnumerable<byte> chunks = change != "split" ? Chunk(data)
            : data.Take(5).SelectMany(value => Chunk(new[] { value })).Concat(Chunk(data.Skip(5).Take(data.Length - 10).ToArray())).Concat(data.Skip(data.Length - 5).SelectMany(value => Chunk(new[] { value })));
        byte[] changed = png.Take(first).Concat(chunks).Concat(png.Skip(end)).ToArray();
        long retained = OfficeRasterGuards.MaxDecodedBytes - changed.LongLength - photo.PixelBuffer.LongLength - 128L * 1024L;

        Assert.Equal(valid, OfficePngReader.TryDecode(changed, default, 0L, out _));
        Assert.Equal(valid, OfficePngReader.TryDecode(changed, default, retained, out OfficeRasterImage? low));
        if (valid) Assert.Equal(photo.PixelBuffer, low!.PixelBuffer);
        if (change != "trailing") Assert.Equal(valid, OfficePngReader.TryDecodeReduced(changed, 4, default, out _));

        static byte[] Chunk(byte[] content) {
            byte[] body = Join(Encoding.ASCII.GetBytes("IDAT"), content);
            uint crc = OfficeIMO.Drawing.OfficeCrc32.Compute(body, 0, body.Length);
            return Join(Join(BigEndian((uint)content.Length), body), BigEndian(crc));
        }
        static byte[] BigEndian(uint value) => new[] { (byte)(value >> 24), (byte)(value >> 16), (byte)(value >> 8), (byte)value };
    }

    [Fact]
    public void AppendedVideoAndGainMapDoNotPreventReadingThePhoto() {
        byte[] jpeg = Photo(64, 48, gray: false).ToBytes(OfficeImageExportFormat.Jpeg);
        byte[] expected = OfficeRasterImage.Load(jpeg).PixelBuffer;
        byte[] video = Encoding.ASCII.GetBytes("\0\0\0\u0018ftypmp42 video data");
        byte[] WithDescription(string property) => OfficeImageMetadata.Apply(jpeg, new OfficeImageMetadata {
            XmpProfile = Encoding.UTF8.GetBytes("<x:xmpmeta xmlns:x=\"adobe:ns:meta/\"><rdf:RDF xmlns:rdf=\"http://www.w3.org/1999/02/22-rdf-syntax-ns#\"><rdf:Description rdf:about=\"\" xmlns:GCamera=\"http://ns.google.com/photos/1.0/camera/\" " + property + "</rdf:Description></rdf:RDF></x:xmpmeta>")
        });
        byte[] motionPhoto = WithDescription("GCamera:MotionPhoto=\"1\">");

        foreach (byte[] photo in new[] { Join(motionPhoto, video), Join(jpeg, video), Join(jpeg, jpeg) }) {
            Assert.Equal(expected, OfficeRasterImage.Load(photo).PixelBuffer);
        }
        // The strict file check accepts data after the picture only when the file announces it.
        Assert.True(OfficeImageReader.TryValidateContent(Join(motionPhoto, video), "photo.jpg", out _));
        Assert.True(OfficeImageReader.TryValidateContent(Join(WithDescription("><GCamera:MicroVideo>1</GCamera:MicroVideo>"), video), "photo.jpg", out _));
        foreach (string other in new[] { "><!-- GCamera:MotionPhoto=\"1\" -->", "GCamera:MotionPhoto=\"10\">", "GCamera:MotionPhoto=\"0\">" }) {
            Assert.False(OfficeImageReader.TryValidateContent(Join(WithDescription(other), video), "photo.jpg", out _), other);
        }
        Assert.False(OfficeImageReader.TryValidateContent(Join(jpeg, video), "photo.jpg", out _));
        Assert.False(OfficeRasterImage.TryLoad(Join(jpeg.AsSpan(0, jpeg.Length - 2).ToArray(), video), out _));
    }

    [Fact]
    public void ResizingAPhotoReportsThatItsVideoIsLeftOut() {
        byte[] photo = Join(Photo(64, 48, gray: false).ToBytes(OfficeImageExportFormat.Jpeg), new byte[100]);

        OfficeImageOptimizationResult result = OfficeImageOptimizer.Optimize(photo, new OfficeImageOptimizationRequest(32, 32));

        Assert.Equal(OfficeImageOptimizationStatus.Optimized, result.Status);
        Assert.Contains(result.Metadata.Diagnostics, note => note.Code == "IMAGE_APPENDED_DATA_REMOVED");
    }

    // The pixels and the file take 74 MB each, so together with the new version of the file and its copy they exceed the limit.
    [Theory]
    [InlineData(OfficeImageExportFormat.Png)]
    [InlineData(OfficeImageExportFormat.Tiff)]
    public void LargePhotoIsWrittenWithItsMetadata(OfficeImageExportFormat format) {
        const int size = 4300;
        var pixels = new byte[size * size * 4];
        for (int index = 0; index < pixels.Length; index += 4) {
            pixels[index] = (byte)index; pixels[index + 1] = (byte)(index >> 10); pixels[index + 2] = (byte)(index >> 18); pixels[index + 3] = 255;
        }
        var metadata = new OfficeImageMetadata { XmpProfile = Encoding.UTF8.GetBytes("<x:xmpmeta xmlns:x=\"adobe:ns:meta/\"/>") };
        metadata.SetExifValue(OfficeExifTag.Make, "Camera");

        byte[] encoded = OfficeRasterImage.FromOwnedRgba32(size, size, pixels).ToBytes(format, new OfficeRasterEncodingOptions {
            Metadata = metadata, Png = new OfficePngEncodeOptions { Compression = OfficePngCompression.Stored },
            Tiff = new OfficeTiffEncodeOptions { Compression = OfficeTiffCompression.None }
        });

        Assert.InRange(encoded.Length, 70_000_000, 80_000_000);
        OfficeImageMetadata read = OfficeImageMetadata.Read(encoded);
        Assert.Equal(metadata.XmpProfile, read.XmpProfile);
        Assert.Equal("Camera", read.GetExifValue(OfficeExifTag.Make)!.Value);
    }

    [Theory]
    [InlineData(OfficeImageExportFormat.Png)]
    [InlineData(OfficeImageExportFormat.Tiff)]
    public void MetadataIsWrittenTheSameWhenTheFileDoesNotFitTwice(OfficeImageExportFormat format) {
        byte[] encoded = Photo(1205, 899, gray: false).ToBytes(format, new OfficeRasterEncodingOptions { Png = new OfficePngEncodeOptions { Compression = OfficePngCompression.Stored } });
        var metadata = new OfficeImageMetadata { XmpProfile = Encoding.UTF8.GetBytes("<x:xmpmeta xmlns:x=\"adobe:ns:meta/\"/>") };
        metadata.SetExifValue(OfficeExifTag.Make, "Camera");
        // Leaves room for the file and its new version, but not for another copy.
        long retained = OfficeRasterGuards.MaxDecodedBytes - encoded.LongLength * 5L / 2L;

        Assert.Equal(OfficeImageMetadata.Apply(encoded, metadata), OfficeImageMetadata.ApplyCore(encoded, metadata, default, retained));
    }

    private static void AssertSamePixelsWithLittleMemory(byte[] jpeg, long pixels, int samplesPerPixel) {
        long retained = LargestRetainedBytes(jpeg);
        // The pixels, the file and all samples together no longer fit, so this did not take the normal route.
        Assert.True(retained + jpeg.Length + pixels * (4 + samplesPerPixel) > OfficeRasterGuards.MaxDecodedBytes);
        foreach (bool highQualityChroma in new[] { true, false }) {
            var options = new OfficeJpegDecodeOptions(highQualityChroma: highQualityChroma);
            Assert.True(OfficeJpegCodec.TryDecode(jpeg, default, 0L, out OfficeRasterImage? normal, options));
            Assert.True(OfficeJpegCodec.TryDecode(jpeg, default, retained, out OfficeRasterImage? low, options));
            Assert.Equal((normal!.Width, normal.Height), (low!.Width, low.Height));
            Assert.Equal(normal.PixelBuffer, low.PixelBuffer);
        }
    }

    private static long LargestRetainedBytes(byte[] jpeg) {
        long fits = 0L, refused = OfficeRasterGuards.MaxDecodedBytes;
        while (refused - fits > 1024L) {
            long middle = (fits + refused) / 2L;
            if (OfficeJpegCodec.TryDecode(jpeg, default, middle, out _)) fits = middle; else refused = middle;
        }
        return fits;
    }

    private static OfficeRasterImage Photo(int width, int height, bool gray) {
        var image = new OfficeRasterImage(width, height);
        for (int y = 0; y < height; y++) for (int x = 0; x < width; x++) {
            byte red = (byte)(x * 255 / width), green = (byte)(y * 255 / height), blue = (byte)((x / 9 + y / 7) % 2 * 120 + (x * y & 31));
            image.SetPixel(x, y, gray ? OfficeColor.FromRgb(blue, blue, blue) : OfficeColor.FromRgb(red, green, blue));
        }
        return image;
    }

    private static byte[] Join(byte[] first, byte[] second) => Enumerable.Concat(first, second).ToArray();

    private sealed class WriteOnlyStream(Stream target) : Stream {
        public override bool CanRead => false;
        public override bool CanSeek => false;
        public override bool CanWrite => true;
        public override long Length => throw new NotSupportedException();
        public override long Position { get => throw new NotSupportedException(); set => throw new NotSupportedException(); }
        public override void Flush() { }
        public override int Read(byte[] buffer, int offset, int count) => throw new NotSupportedException();
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => target.Write(buffer, offset, count);
    }
}
