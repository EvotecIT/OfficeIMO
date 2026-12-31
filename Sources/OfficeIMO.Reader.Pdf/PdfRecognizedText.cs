using OfficeIMO.Pdf;

namespace OfficeIMO.Reader.Pdf;

/// <summary>Where a page already holds the words of its scans, as the hidden text that recognition software writes over a picture.</summary>
internal sealed class PdfRecognizedText {
    // The page is divided into fields, so that asking for one of many pictures does not go through all of the text.
    private const int Fields = 128;
    private const double Tolerance = 1D;
    private readonly double _left, _bottom, _width, _height;
    // Letters in the fields to the left of and below each corner.
    private readonly int[,] _letters = new int[Fields + 1, Fields + 1];

    private PdfRecognizedText(PdfLogicalPage page) {
        PdfPageBox? box = page.Geometry.EffectiveBox;
        _left = box?.Left ?? 0D;
        _bottom = box?.Bottom ?? 0D;
        _width = (box?.Right ?? page.Width) - _left;
        _height = (box?.Top ?? page.Height) - _bottom;
    }

    /// <summary>Returns null when the page has no such text.</summary>
    internal static PdfRecognizedText? Find(PdfLogicalPage page) {
        const int hiddenTextMode = 3;
        // A hidden stamp or page number is not the text of a picture.
        const int minimumLetters = 20;
        var result = new PdfRecognizedText(page);
        if (!(result._width > 0D && result._height > 0D)) return null;
        int total = 0;
        foreach (PdfTextSpan run in page.Analysis.DecodedRuns) {
            if (run.TextRenderingMode != hiddenTextMode || !PdfPageInteractionMap.HasReadableText(run)) continue;
            double x = (run.X - result._left) / result._width, y = (run.Y - result._bottom) / result._height;
            if (!(x >= 0D && x < 1D && y >= 0D && y < 1D)) continue;
            int letters = run.Text.Count(char.IsLetterOrDigit);
            total += letters;
            result._letters[(int)(x * Fields) + 1, (int)(y * Fields) + 1] += letters;
        }
        if (total < minimumLetters) return null;
        for (int x = 1; x <= Fields; x++) {
            for (int y = 1; y <= Fields; y++) result._letters[x, y] += result._letters[x - 1, y] + result._letters[x, y - 1] - result._letters[x - 1, y - 1];
        }
        return result;
    }

    /// <summary>
    /// The pictures without recognized words. The parts of a scan stored in strips or tiles count as one picture, and a
    /// picture inside a recognized one, such as a photo of a page stored in layers, belongs to it.
    /// </summary>
    internal IEnumerable<(double Left, double Bottom, double Right, double Top)> FindUnread(
        IEnumerable<(double Left, double Bottom, double Right, double Top)> pictures, CancellationToken cancellationToken) {
        const int comparedPictures = 32;
        List<(double Left, double Bottom, double Right, double Top)> joined = Join(pictures
            .OrderBy(static item => item.Left).ThenBy(static item => item.Right).ThenBy(static item => item.Bottom), upwards: true);
        joined = Join(joined.OrderBy(static item => item.Bottom).ThenBy(static item => item.Top).ThenBy(static item => item.Left), upwards: false);
        cancellationToken.ThrowIfCancellationRequested();
        var read = new HashSet<(double, double, double, double)>(joined.Where(item => HasLetters(item.Left, item.Bottom, item.Right, item.Top)));
        (double Left, double Bottom, double Right, double Top)[] largest = joined.Where(item => read.Contains(item))
            .OrderByDescending(static item => (item.Right - item.Left) * (item.Top - item.Bottom)).Take(comparedPictures).ToArray();
        return joined.Where(item => !read.Contains(item) && !largest.Any(outer => item.Left >= outer.Left - Tolerance && item.Right <= outer.Right + Tolerance &&
            item.Bottom >= outer.Bottom - Tolerance && item.Top <= outer.Top + Tolerance));
    }

    // Joins neighbors that share a whole side.
    private static List<(double Left, double Bottom, double Right, double Top)> Join(IEnumerable<(double Left, double Bottom, double Right, double Top)> pictures, bool upwards) {
        var result = new List<(double Left, double Bottom, double Right, double Top)>();
        foreach (var picture in pictures) {
            if (result.Count > 0) {
                var last = result[result.Count - 1];
                bool continues = upwards
                    ? Near(last.Left, picture.Left) && Near(last.Right, picture.Right) && picture.Bottom <= last.Top + Tolerance
                    : Near(last.Bottom, picture.Bottom) && Near(last.Top, picture.Top) && picture.Left <= last.Right + Tolerance;
                if (continues) {
                    result[result.Count - 1] = upwards
                        ? (last.Left, last.Bottom, last.Right, Math.Max(last.Top, picture.Top))
                        : (last.Left, last.Bottom, Math.Max(last.Right, picture.Right), last.Top);
                    continue;
                }
            }
            result.Add(picture);
        }
        return result;

        static bool Near(double first, double second) => Math.Abs(first - second) <= Tolerance;
    }

    private bool HasLetters(double left, double bottom, double right, double top) {
        int x1 = Field((left - _left) / _width), x2 = Field((right - _left) / _width), y1 = Field((bottom - _bottom) / _height), y2 = Field((top - _bottom) / _height);
        return x2 > x1 && y2 > y1 && _letters[x2, y2] - _letters[x1, y2] - _letters[x2, y1] + _letters[x1, y1] > 0;

        // The nearest field border.
        static int Field(double share) => (int)Math.Round(Math.Max(0D, Math.Min(1D, share)) * Fields);
    }
}
