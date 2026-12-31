using OfficeIMO.Drawing;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class JpegComponentBandsTests {
    [Theory]
    [InlineData(OfficeJpegSubsampling.Y444)]
    [InlineData(OfficeJpegSubsampling.Y422)]
    [InlineData(OfficeJpegSubsampling.Y420)]
    public void ComponentsDoNotDependOnWhatFollowsTheScan(OfficeJpegSubsampling subsampling) {
        const int Width = 61, Height = 45;
        var rgba = new byte[Width * Height * 4];
        for (int i = 0; i < rgba.Length; i++) rgba[i] = (i & 3) == 3 ? byte.MaxValue : (byte)(i * 7 ^ i / Width);
        byte[] jpeg = OfficeJpegWriter.WriteRgba(Width, Height, rgba, Width * 4, new OfficeJpegEncodeOptions { Quality = 90, Subsampling = subsampling });
        Assert.Equal(0xD9, jpeg[jpeg.Length - 1]);
        // The rows can be written while the scan is read only when nothing but the end follows it.
        byte[] commented = jpeg.Take(jpeg.Length - 2).Concat(new byte[] { 0xFF, 0xFE, 0, 3, 65, 0xFF, 0xD9 }).ToArray();

        foreach (int? transform in new int?[] { null, 0, 1 }) {
            Assert.True(OfficeJpegCodec.TryDecodeColorComponents(jpeg, transform, true, out byte[] actual, out int width, out int height, out int count));
            Assert.True(OfficeJpegCodec.TryDecodeColorComponents(commented, transform, true, out byte[] expected, out _, out _, out _));
            Assert.Equal((Width, Height, 3), (width, height, count));
            Assert.Equal(expected, actual);
        }
    }
}
