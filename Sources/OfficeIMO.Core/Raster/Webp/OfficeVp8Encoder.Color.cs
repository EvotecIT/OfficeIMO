// Adapted from CodeGlyphX commit 3c9103da07623e15804450ec0bca284bfcbf4a2c.
// OfficeIMO's copy is licensed under the repository's MIT license by the original author.
// OfficeIMO adaptation adds bounded output, cancellation, and shared prediction/reconstruction.

namespace OfficeIMO.Drawing;

internal sealed partial class OfficeVp8Encoder {
    /// <summary>
    /// Converts the image to 4:2:0 planes padded to whole macroblocks. The padding repeats the last column and row.
    /// </summary>
    private void ConvertRgbaToYuv420(byte[] rgba, int width, int height, int stride, int paddedWidth, int paddedHeight,
        out byte[] yPlane, out byte[] uPlane, out byte[] vPlane) {
        int chromaWidth = (width + 1) >> 1, chromaHeight = (height + 1) >> 1;
        int paddedChromaWidth = paddedWidth / 2, paddedChromaHeight = paddedHeight / 2;
        yPlane = new byte[checked(paddedWidth * paddedHeight)];
        uPlane = new byte[checked(paddedChromaWidth * paddedChromaHeight)];
        vPlane = new byte[uPlane.Length];

        for (int y = 0; y < height; y++) {
            if ((y & 15) == 0) Checkpoint();
            int at = y * stride, to = y * paddedWidth;
            for (int x = 0; x < width; x++, at += 4) {
                yPlane[to + x] = ClampToByte(16 + ((16839 * rgba[at] + 33059 * rgba[at + 1] + 6420 * rgba[at + 2] + 32768) >> 16));
            }
        }
        for (int y = 0; y < chromaHeight; y++) {
            if ((y & 15) == 0) Checkpoint();
            int upper = 2 * y * stride, to = y * paddedChromaWidth;
            // An odd last row or column averages the pixels it has; counting them twice gives the same average.
            int lower = 2 * y + 1 < height ? upper + stride : upper;
            for (int x = 0; x < chromaWidth; x++) {
                int left = 8 * x, right = 2 * x + 1 < width ? left + 4 : left;
                int sumU = 0, sumV = 0;
                AddChroma(rgba, upper + left, ref sumU, ref sumV);
                AddChroma(rgba, upper + right, ref sumU, ref sumV);
                AddChroma(rgba, lower + left, ref sumU, ref sumV);
                AddChroma(rgba, lower + right, ref sumU, ref sumV);
                uPlane[to + x] = ClampToByte(128 + ((sumU + 2) >> 2));
                vPlane[to + x] = ClampToByte(128 + ((sumV + 2) >> 2));
            }
        }
        PadPlane(yPlane, width, height, paddedWidth, paddedHeight);
        PadPlane(uPlane, chromaWidth, chromaHeight, paddedChromaWidth, paddedChromaHeight);
        PadPlane(vPlane, chromaWidth, chromaHeight, paddedChromaWidth, paddedChromaHeight);
    }

    private static void AddChroma(byte[] rgba, int at, ref int sumU, ref int sumV) {
        int r = rgba[at], g = rgba[at + 1], b = rgba[at + 2];
        sumU += (-9719 * r - 19081 * g + 28800 * b + 32768) >> 16;
        sumV += (28800 * r - 24116 * g - 4684 * b + 32768) >> 16;
    }

    private void PadPlane(byte[] plane, int width, int height, int paddedWidth, int paddedHeight) {
        if (width != paddedWidth) {
            for (int y = 0; y < height; y++) {
                byte last = plane[y * paddedWidth + width - 1];
                for (int x = width; x < paddedWidth; x++) plane[y * paddedWidth + x] = last;
            }
        }
        for (int y = height; y < paddedHeight; y++) {
            Checkpoint();
            Buffer.BlockCopy(plane, (height - 1) * paddedWidth, plane, y * paddedWidth, paddedWidth);
        }
    }
}
