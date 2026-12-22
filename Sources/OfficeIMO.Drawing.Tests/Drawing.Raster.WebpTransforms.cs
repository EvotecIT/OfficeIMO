using OfficeIMO.Drawing;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class DrawingWebpTransformTests {
    [Fact]
    public void SelectedNeighborPreservesAllChannelDistancesAndTopOnTies() {
        Assert.Equal(0xFF000000U, OfficeWebpCodec.PredictVp8l(11, 0x00FFFFFFU, 0xFF000000U, 0x80808080U, 0));
        var random = new Random(11011);
        byte[] colors = new byte[12];
        for (int index = 0; index < 8192; index++) {
            random.NextBytes(colors);
            uint left = BitConverter.ToUInt32(colors, 0), top = BitConverter.ToUInt32(colors, 4), corner = BitConverter.ToUInt32(colors, 8);
            int leftDistance = 0, topDistance = 0;
            for (int shift = 0; shift < 32; shift += 8) {
                int l = (int)(left >> shift) & 255, t = (int)(top >> shift) & 255;
                int estimate = l + t - ((int)(corner >> shift) & 255);
                leftDistance += Math.Abs(estimate - l);
                topDistance += Math.Abs(estimate - t);
            }
            uint expected = leftDistance < topDistance ? left : top;
            Assert.Equal(expected, OfficeWebpCodec.PredictVp8l(11, left, top, corner, 0));
        }
        uint first = 0x11223344U, second = 0x44332211U;
        Assert.Equal(second, OfficeWebpCodec.PredictVp8l(11, first, second, 0x00000000U, 0));
    }

    [Theory]
    [InlineData(1, 39)]
    [InlineData(39, 1)]
    [InlineData(8, 9)]
    [InlineData(17, 13)]
    [InlineData(65, 33)]
    [InlineData(257, 131)]
    public void PredictorReconstructionPreservesRowsBordersAndHiddenTransparentColor(int width, int height) {
        var source = new OfficeRasterImage(width, height);
        var random = new Random(width * 997 + height);
        for (int y = 0; y < height; y++) {
            for (int x = 0; x < width; x++) {
                source.SetPixel(x, y, OfficeColor.FromRgba((byte)random.Next(256),
                    (byte)(x * 17 + y * 31), (byte)random.Next(256),
                    (byte)((x + y) % 3 == 0 ? 0 : random.Next(256))));
            }
        }
        byte[] expected = source.GetPixels();
        byte[] encoded = OfficeWebpCodec.Encode(source);
        Assert.True(OfficeRasterImageDecoder.TryDecode(encoded, out var decoded));
        Assert.NotNull(decoded);
        Assert.Equal(expected, decoded.GetPixels());
        Assert.Equal(expected, source.GetPixels());
    }

    [Fact]
    public void EveryLosslessPredictorRunMatchesThePixelFormulaAndRestoresThePixels() {
        // 23 pixels leave a tail after every vector width; the last one takes its top-right
        // neighbour from the start of its own row.
        const int width = 23, height = 40;
        var random = new Random(23);
        var pixels = new uint[width * height];
        for (int index = 0; index < pixels.Length; index++) {
            // Small steps around a shared colour make ties and negative half steps common; noise reaches the clamps.
            pixels[index] = index % 3 == 0
                ? (uint)random.Next(1 << 16) << 16 | (uint)random.Next(1 << 16)
                : 0x80408020U + (uint)random.Next(4) * 0x01000100U + (uint)random.Next(4) * 0x00010001U;
        }
        for (int mode = 0; mode < 14; mode++) {
            var residuals = new uint[pixels.Length];
            var greenResiduals = new uint[pixels.Length];
            var restored = (uint[])pixels.Clone();
            for (int y = 1; y < height; y++) {
                int row = y * width;
                OfficeWebpCodec.WriteVp8lResiduals(pixels, width, y, 1, width, mode, false, residuals, row + 1);
                OfficeWebpCodec.WriteVp8lResiduals(pixels, width, y, 1, width, mode, true, greenResiduals, row + 1);
                for (int index = row + 1; index < row + width; index++) {
                    uint prediction = OfficeWebpCodec.PredictVp8l(mode, pixels[index - 1], pixels[index - width],
                        pixels[index - width - 1], pixels[index - width + 1]);
                    uint expected = 0;
                    for (int shift = 0; shift < 32; shift += 8) {
                        expected |= (((pixels[index] >> shift) - (prediction >> shift)) & 255U) << shift;
                    }
                    Assert.Equal(expected, residuals[index]);
                    uint green = (expected >> 8) & 255U;
                    Assert.Equal((expected & 0xFF00FF00U) | (((expected >> 16) - green) & 255U) << 16 | ((expected - green) & 255U),
                        greenResiduals[index]);
                    restored[index] = residuals[index];
                }
                OfficeWebpCodec.PredictVp8lRun(restored, mode, row + 1, row + width, width);
            }
            Assert.Equal(pixels, restored);
        }
    }

    [Theory]
    [InlineData(2)]
    [InlineData(3)]
    [InlineData(5)]
    public void MixedPredictorBlocksRestoreFromEveryBatchOfRows(int sizeBits) {
        const int width = 75, height = 41;
        var random = new Random(75 + sizeBits);
        var pixels = new uint[width * height];
        for (int index = 0; index < pixels.Length; index++) {
            pixels[index] = random.Next(3) == 0 ? (uint)random.Next() * 2U : 0x80408020U + (uint)random.Next(4) * 0x01010101U;
        }
        int blocksWide = (width + (1 << sizeBits) - 1) >> sizeBits;
        var modes = new uint[blocksWide * ((height + (1 << sizeBits) - 1) >> sizeBits)];
        for (int block = 0; block < modes.Length; block++) modes[block] = (uint)random.Next(14) << 8;
        var residuals = new uint[pixels.Length];
        for (int y = 0; y < height; y++) {
            for (int x = 0; x < width; x++) {
                int index = y * width + x;
                int mode = (int)(modes[(y >> sizeBits) * blocksWide + (x >> sizeBits)] >> 8);
                // The first row predicts from the left and the first column from above, whatever the block says.
                uint prediction = index == 0 ? 0xFF000000U : y == 0 ? pixels[index - 1] : x == 0 ? pixels[index - width]
                    : OfficeWebpCodec.PredictVp8l(mode, pixels[index - 1], pixels[index - width], pixels[index - width - 1], pixels[index - width + 1]);
                for (int shift = 0; shift < 32; shift += 8) {
                    residuals[index] |= (((pixels[index] >> shift) - (prediction >> shift)) & 255U) << shift;
                }
            }
        }
        var transform = new OfficeWebpCodec.Vp8lTransform(0, width, width, sizeBits, modes, blocksWide);
        foreach (int batch in new[] { 1, 4, 7 }) {
            var restored = (uint[])residuals.Clone();
            for (int y = 0; y < height; y += batch) {
                OfficeWebpCodec.ApplyVp8lPredictorRows(restored, width, y, Math.Min(height, y + batch), transform);
            }
            Assert.Equal(pixels, restored);
        }
    }
}
