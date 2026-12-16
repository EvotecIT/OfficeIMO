using OfficeIMO.Drawing;
using Xunit;

namespace OfficeIMO.Tests;

public partial class DrawingRasterTests {
    [Fact]
    public void RasterMemorySlicesIncludeTheirBackingArrayInEveryBudget() {
        byte[] encoded = new OfficeRasterImage(2, 2).ToBytes(OfficeImageExportFormat.Png);
        byte[] storage = new byte[2 * 1024 * 1024];
        encoded.CopyTo(storage, 1);
        ReadOnlyMemory<byte> slice = storage.AsMemory(1, encoded.Length);
        var options = new OfficeRasterDecodeOptions { RetainedManagedBytes = OfficeRasterGuards.MaxDecodedBytes - storage.Length };
        Assert.False(OfficeRasterImage.TryLoad(slice, out _, options));
        Assert.False(OfficeRasterFrames.TryLoad(slice, out _, options));
        Assert.False(OfficeRasterImage.TryInspect(slice, out _, options));
        Assert.Throws<InvalidDataException>(() => OfficeRasterImage.Load(slice, options));
        Assert.Throws<InvalidDataException>(() => OfficeRasterFrames.Load(slice, options));
        Assert.Throws<InvalidDataException>(() => OfficeRasterImage.Inspect(slice, options));
        Assert.True(OfficeRasterImage.TryLoad(encoded, out _, options));
        Assert.Equal(2, OfficeRasterImage.Load(slice).Width);
        Assert.Single(OfficeRasterFrames.Load(slice));
        Assert.Single(OfficeRasterImage.Inspect(slice).Frames);
    }

    [Fact]
    public void OversizeRasterInputIsRejectedBeforeAccessingPayload() {
        using var owner = new UnreadableImageMemory();
        ReadOnlyMemory<byte> input = owner.Slice;
        var options = new OfficeRasterDecodeOptions { MaxEncodedBytes = 1 };
        Assert.False(OfficeRasterImage.TryLoad(input, out _, options));
        Assert.False(OfficeRasterFrames.TryLoad(input, out _, options));
        Assert.False(OfficeRasterImage.TryInspect(input, out _, options));
        Assert.Throws<InvalidDataException>(() => OfficeRasterImage.Load(input, options));
        Assert.Throws<InvalidDataException>(() => OfficeRasterFrames.Load(input, options));
        Assert.Throws<InvalidDataException>(() => OfficeRasterImage.Inspect(input, options));
    }

    private sealed class UnreadableImageMemory : System.Buffers.MemoryManager<byte> {
        public ReadOnlyMemory<byte> Slice => CreateMemory(3).Slice(1);
        public override Span<byte> GetSpan() => throw new InvalidOperationException("The payload was read.");
        public override System.Buffers.MemoryHandle Pin(int elementIndex = 0) => throw new NotSupportedException();
        public override void Unpin() { }
        protected override void Dispose(bool disposing) { }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task AsyncRasterReadsCountTheEntireBackingStoreOfASlice(bool frames) {
        byte[] encoded = new OfficeRasterImage(2, 2).ToBytes(OfficeImageExportFormat.Png);
        byte[] storage = new byte[2 * 1024 * 1024];
        encoded.CopyTo(storage, 1);
        using var stream = new MemoryStream(storage, 0, encoded.Length + 1, writable: false, publiclyVisible: true);
        stream.Position = 1;
        var options = new OfficeRasterDecodeOptions { RetainedManagedBytes = OfficeRasterGuards.MaxDecodedBytes - storage.Length };
        if (frames) {
            Assert.Throws<InvalidDataException>(() => OfficeRasterFrames.Load(stream, options));
            await Assert.ThrowsAsync<InvalidDataException>(() => OfficeRasterFrames.LoadAsync(stream, options));
            Assert.Single(await OfficeRasterFrames.LoadAsync(stream));
        } else {
            Assert.Throws<InvalidDataException>(() => OfficeRasterImage.Load(stream, options));
            await Assert.ThrowsAsync<InvalidDataException>(() => OfficeRasterImage.LoadAsync(stream, options));
            Assert.Equal(2, (await OfficeRasterImage.LoadAsync(stream)).Width);
        }
        Assert.Equal(1, stream.Position);
    }

    [Theory]
    [InlineData(OfficeImageExportFormat.Jpeg)]
    [InlineData(OfficeImageExportFormat.Tiff)]
    public void StoredSampleDecodingDefersOrientationWithoutChangingTheDefault(OfficeImageExportFormat format) {
        var source = new OfficeRasterImage(3, 2);
        source.SetPixel(0, 0, OfficeColor.Red);
        source.SetPixel(1, 0, OfficeColor.Lime);
        source.SetPixel(2, 0, OfficeColor.Blue);
        source.SetPixel(0, 1, OfficeColor.White);
        source.SetPixel(1, 1, OfficeColor.Black);
        source.SetPixel(2, 1, OfficeColor.Yellow);
        byte[] encoded = OfficeRasterImageEncoder.Encode(source, format);
        var metadata = OfficeImageMetadata.Read(encoded);
        metadata.SetExifValue(OfficeExifTag.Orientation, (ushort)6);
        byte[] tagged = OfficeImageMetadata.Apply(encoded, metadata);

        OfficeRasterImage deferred = OfficeRasterImage.Load(tagged, new OfficeRasterDecodeOptions { ApplyExifOrientation = false });
        OfficeRasterImage upright = deferred.AutoOrient();
        Assert.NotNull(deferred.Metadata!.GetExifValue(OfficeExifTag.Orientation));
        Assert.Null(upright.Metadata!.GetExifValue(OfficeExifTag.Orientation));
        byte[] saved = upright.ToBytes(format, new OfficeRasterEncodingOptions { Metadata = upright.Metadata });
        OfficeRasterImage reopened = OfficeRasterImage.Load(saved);
        Assert.Equal(2, reopened.Width);
        Assert.Equal(3, reopened.Height);

        Assert.True(OfficeRasterImageDecoder.TryDecode(tagged, out var display));
        Assert.True(OfficeRasterImageDecoder.TryDecodeFrames(tagged, out var storedFrames,
            new OfficeRasterDecodeOptions { ApplyExifOrientation = false }));
        OfficeRasterImage stored = storedFrames![0].Image;
        Assert.Equal(3, stored.Width);
        Assert.Equal(2, stored.Height);
        Assert.Equal(2, display!.Width);
        Assert.Equal(3, display.Height);
        Assert.Equal(OfficeRasterTransforms.AutoOrient(stored, 6).GetPixels(), display.GetPixels());

        if (format == OfficeImageExportFormat.Jpeg) {
            var direct = OfficeJpegCodec.Decode(tagged,
                new OfficeJpegDecodeOptions(highQualityChroma: true, allowTruncated: false, ignoreExifOrientation: true));
            Assert.Equal(stored.GetPixels(), direct.GetPixels());
        }
    }
}
