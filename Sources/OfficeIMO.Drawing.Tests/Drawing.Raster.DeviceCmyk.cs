using OfficeIMO.Drawing;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class DrawingRasterDeviceCmykTests {
    [Theory]
    [InlineData(255, 0, 0, 0, 0, 173, 239)]
    [InlineData(0, 255, 255, 0, 237, 28, 36)]
    [InlineData(0, 0, 0, 255, 35, 31, 32)]
    [InlineData(0, 0, 0, 0, 255, 255, 255)]
    [InlineData(51, 128, 153, 13, 193, 121, 91)]
    public void PicturesWithoutProfileHaveThePressColorsOfPdfPages(byte cyan, byte magenta, byte yellow, byte black, int red, int green, int blue) {
        // Adobe's CMYK files store inverted inks. The writer takes 255 minus C, M and Y, then K, and stores them as they are.
        byte[] inks = { cyan, magenta, yellow, (byte)(255 - black) };
        var pixels = new byte[16 * 16 * 4];
        for (int i = 0; i < pixels.Length; i++) pixels[i] = inks[i % 4];
        byte[] jpeg = OfficeJpegWriter.WriteRgba(16, 16, pixels, 16 * 4, new OfficeJpegEncodeOptions { Quality = 100, FourInks = true });

        Assert.True(OfficeRasterImageDecoder.TryDecode(jpeg, out OfficeRasterImage? image));

        OfficeColor actual = image!.GetPixel(8, 8), page = OfficeColorSpaceConverter.FromCmyk(cyan / 255D, magenta / 255D, yellow / 255D, black / 255D);
        Assert.Equal((red, green, blue), ((int)page.R, (int)page.G, (int)page.B));
        Assert.InRange(actual.R, red - 2, red + 2);
        Assert.InRange(actual.G, green - 2, green + 2);
        Assert.InRange(actual.B, blue - 2, blue + 2);
    }
}

/// <summary>Compares decoded CMYK pixels with fixtures that store each ink plus black, cut off at 255 and subtracted from 255.</summary>
internal static class DeviceCmykReference {
    internal static int[] ToRgb(double cyan, double magenta, double yellow, double black) {
        OfficeColor color = OfficeColorSpaceConverter.FromCmyk(cyan, magenta, yellow, black);
        return new int[] { color.R, color.G, color.B };
    }

    /// <summary>True when an amount of black exists that explains both the fixture and the decoded color. The fixture does not store it.</summary>
    internal static bool Matches(byte[] fixture, int offset, OfficeColor actual, int tolerance) {
        int[] sums = { 255 - fixture[offset], 255 - fixture[offset + 1], 255 - fixture[offset + 2] };
        int most = Math.Min(sums[0], Math.Min(sums[1], sums[2]));
        for (int black = 0; black <= most; black++) {
            // A sum of 255 was cut off, so that ink lies anywhere from the rest up to full. The color is linear in each ink:
            // its extremes are at the ends of these ranges.
            int[] low = { 255, 255, 255 }, high = new int[3];
            for (int corner = 0; corner < 8; corner++) {
                double Ink(int c) => (sums[c] == 255 && (corner >> c & 1) == 1 ? 255 : sums[c] - black) / 255D;
                int[] color = ToRgb(Ink(0), Ink(1), Ink(2), black / 255D);
                for (int c = 0; c < 3; c++) { low[c] = Math.Min(low[c], color[c]); high[c] = Math.Max(high[c], color[c]); }
                if (sums[0] != 255 && sums[1] != 255 && sums[2] != 255) break;
            }
            if (Within(actual.R, 0) && Within(actual.G, 1) && Within(actual.B, 2)) return true;
            bool Within(int value, int c) => value >= low[c] - tolerance && value <= high[c] + tolerance;
        }
        return false;
    }
}
