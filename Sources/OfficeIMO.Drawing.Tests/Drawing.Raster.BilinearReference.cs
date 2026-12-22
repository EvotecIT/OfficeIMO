using OfficeIMO.Drawing;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class DrawingRasterBilinearReferenceTests {
    [Theory]
    // Halving and doubling put many channels exactly between two bytes; the odd sizes put them close to it.
    [InlineData(64, 48, 32, 24)]
    [InlineData(64, 48, 128, 96)]
    [InlineData(64, 49, 32, 24)]
    [InlineData(1300, 7, 1100, 5)]
    [InlineData(1, 1, 5, 3)]
    [InlineData(3, 2, 200, 170)]
    public void BilinearResizeEqualsTheDoublePrecisionFormulaForEveryChannel(int sourceWidth, int sourceHeight, int width, int height) {
        var random = new Random(sourceWidth * 31 + width);
        var pixels = new byte[sourceWidth * sourceHeight * 4];
        random.NextBytes(pixels);
        for (int pixel = 0; pixel < pixels.Length; pixel += 4) {
            // Opaque, transparent and partly transparent regions, with repeated colors in the opaque ones.
            int region = pixel / 4 / 11 % 4;
            if (region <= 1) pixels[pixel + 3] = 255;
            if (region == 1) pixels[pixel] = (byte)(pixel / 4 % 2);
            if (region == 2) pixels[pixel + 3] = 0;
        }

        byte[] actual = OfficeRasterResampler.Resize(OfficeRasterImage.FromRgba32(sourceWidth, sourceHeight, pixels),
            width, height, OfficeRasterResamplingMode.Bilinear).GetPixels();

        var expected = new byte[width * height * 4];
        for (int y = 0; y < height; y++) {
            Tap(y, height, sourceHeight, out int top, out int bottom, out double ty);
            for (int x = 0; x < width; x++) {
                Tap(x, width, sourceWidth, out int left, out int right, out double tx);
                int[] taps = {
                    (top * sourceWidth + left) * 4, (top * sourceWidth + right) * 4,
                    (bottom * sourceWidth + left) * 4, (bottom * sourceWidth + right) * 4
                };
                double[] weights = { (1D - tx) * (1D - ty), tx * (1D - ty), (1D - tx) * ty, tx * ty };
                double alpha = 0D;
                for (int tap = 0; tap < 4; tap++) alpha += pixels[taps[tap] + 3] * weights[tap];
                if (alpha <= 0D) continue;
                int target = (y * width + x) * 4;
                for (int channel = 0; channel < 3; channel++) {
                    double sum = 0D;
                    for (int tap = 0; tap < 4; tap++) sum += pixels[taps[tap] + channel] * pixels[taps[tap] + 3] * weights[tap];
                    expected[target + channel] = (byte)Math.Round(sum / alpha);
                }
                expected[target + 3] = (byte)Math.Round(alpha);
            }
        }
        Assert.Equal(expected, actual);
    }

    private static void Tap(int index, int length, int sourceLength, out int first, out int second, out double fraction) {
        double position = (index + 0.5D) * (sourceLength / (double)length) - 0.5D;
        double sample = Math.Max(0D, Math.Min(sourceLength - 1D, position));
        first = (int)Math.Floor(sample);
        second = Math.Min(first + 1, sourceLength - 1);
        fraction = sample - first;
    }
}
