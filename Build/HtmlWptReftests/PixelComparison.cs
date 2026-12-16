using OfficeIMO;
using OfficeIMO.Drawing;

internal sealed record PageDifference(int Page, int MaximumChannelDifference, int DifferentPixels, bool WithinBounds);
internal sealed record ImageComparison(int TestPages, int ReferencePages, IReadOnlyList<PageDifference> Pages, bool Equal);

internal static class PixelComparison {
    internal static ImageComparison Compare(IReadOnlyList<OfficeImageExportResult> test,
        IReadOnlyList<OfficeImageExportResult> reference, FuzzyBounds bounds) {
        var pages = new List<PageDifference>();
        bool equal = test.Count == reference.Count;
        for (int i = 0; i < Math.Min(test.Count, reference.Count); i++) {
            if (test[i].Width != reference[i].Width || test[i].Height != reference[i].Height) {
                equal = false;
                continue;
            }

            byte[] left = test[i].Bytes;
            byte[] right = reference[i].Bytes;
            (int channel, int pixels) = left.AsSpan().SequenceEqual(right) ? (0, 0) : ComparePixels(Decode(left), Decode(right));
            bool withinBounds = pixels == 0
                ? bounds.Channel.Min == 0 || bounds.Pixels.Min == 0
                : bounds.Channel.Contains(channel) && bounds.Pixels.Contains(pixels);
            pages.Add(new PageDifference(i + 1, channel, pixels, withinBounds));
            equal &= withinBounds;
        }
        return new ImageComparison(test.Count, reference.Count, pages, equal);
    }

    private static byte[] Decode(byte[] png) =>
        OfficeRasterImageDecoder.TryDecode(png, out OfficeRasterImage? image) && image != null
            ? image.GetPixels()
            : throw new InvalidDataException("Could not decode the OfficeIMO PNG.");

    private static (int Channel, int Pixels) ComparePixels(byte[] left, byte[] right) {
        int maximum = 0;
        int pixels = 0;
        for (int i = 0; i < left.Length; i += 4) {
            int difference = Math.Max(Math.Abs(left[i] - right[i]),
                Math.Max(Math.Abs(left[i + 1] - right[i + 1]), Math.Abs(left[i + 2] - right[i + 2])));
            if (difference == 0) continue;
            maximum = Math.Max(maximum, difference);
            pixels++;
        }
        return (maximum, pixels);
    }
}
