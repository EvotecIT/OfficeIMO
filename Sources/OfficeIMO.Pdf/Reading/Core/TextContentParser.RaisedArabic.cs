using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal static partial class TextContentParser {
    // Joined letters touch; an inter-word space is well above this fraction of the font size.
    private const double RaisedLetterGap = 0.12D;

    /// <summary>
    /// Joined letters of some Arabic styles step above and below their line through text rise. Letters that follow one
    /// another, touch and differ in rise are one word, so all of them are laid out on its line. A note mark, or a line that is
    /// raised as a whole, keeps its painted position.
    /// </summary>
    /// <param name="spans">The spans in the order they were painted.</param>
    /// <param name="start">The first span of this content stream. Those before it belong to streams already read.</param>
    /// <param name="raised">The rise of each raised span, by index, along and across its baseline on the page.</param>
    private static void KeepRaisedArabicLettersInTheirWord(List<PdfTextSpan> spans, int start, Dictionary<int, (double Along, double Across)> raised) {
        for (int first = start, last; first < spans.Count; first = last + 1) {
            last = first;
            double direction = 0D;
            bool steps = raised.ContainsKey(first);
            while (last + 1 < spans.Count && FollowsInWord(last, last + 1, ref direction)) steps |= raised.ContainsKey(++last);
            if (!steps) continue;

            double line = double.PositiveInfinity, lowest = double.PositiveInfinity, highest = double.NegativeInfinity;
            for (int member = first; member <= last; member++) {
                double across = PaintedRise(member);
                if (Math.Abs(across) < Math.Abs(line)) line = across;
                lowest = Math.Min(lowest, across);
                highest = Math.Max(highest, across);
            }
            if (highest - lowest <= 0.0001D) continue;
            for (int member = first; member <= last; member++) {
                (double risenAlong, double risenAcross) = Rise(member);
                double offset = line - risenAcross;
                if (Math.Abs(offset) > 0.0001D || Math.Abs(risenAlong) > 0.0001D) spans[member].SetLogicalLayoutBaselineOffset(offset, -risenAlong);
            }
        }

        (double Along, double Across) Rise(int index) => raised.TryGetValue(index, out var rise) ? rise : default;

        // Replacement text that starts at a mark already knows where its base letter stands.
        double PaintedRise(int index) => Rise(index).Across + spans[index].LogicalLayoutBaselineOffset;

        bool FollowsInWord(int left, int right, ref double direction) {
            PdfTextSpan previous = spans[left], next = spans[right];
            char previousLetter = FirstArabicLetter(previous.Text), nextLetter = FirstArabicLetter(next.Text);
            if (previousLetter == '\0' || nextLetter == '\0' || previous.IsVisible != next.IsVisible ||
                Math.Abs(previous.RotationDegrees - next.RotationDegrees) > 0.1D) return false;
            double size = PageFontSize(previous);
            if (!(size > 0D) || Math.Abs(PageFontSize(next) - size) > size * 0.01D) return false;

            var coordinates = new PdfTextBaselineCoordinates(previous.RotationDegrees);
            if (Math.Abs(coordinates.Normal(previous) - Rise(left).Across - coordinates.Normal(next) + Rise(right).Across) > size * 0.01D) return false;
            double previousStart = coordinates.Along(previous) - Rise(left).Along, end = previousStart + previous.LogicalLayoutAdvance;
            double nextStart = coordinates.Along(next) - Rise(right).Along, nextEnd = nextStart + next.LogicalLayoutAdvance;
            // The alef of a lam-alef leans over its lam, so the two start at about the same place and share their rise.
            if (Math.Abs(Rise(left).Across - Rise(right).Across) <= size * 0.01D &&
                (IsAlef(previousLetter) && IsLam(nextLetter) || IsLam(previousLetter) && IsAlef(nextLetter)))
                return Math.Min(end, nextEnd) - Math.Max(previousStart, nextStart) >= -size * RaisedLetterGap;

            double step = nextStart + nextEnd > previousStart + end ? 1D : -1D;
            // Letters that turn back start another pass over the line, such as a raised copy of it.
            if (direction != 0D && step != direction) return false;
            double gap = step > 0D ? nextStart - end : previousStart - nextEnd;
            if (gap > size * RaisedLetterGap || gap < -0.5D * Math.Min(previous.LogicalLayoutAdvance, next.LogicalLayoutAdvance)) return false;
            direction = step;
            return true;
        }
    }

    private static double PageFontSize(PdfTextSpan span) {
        span.GetTextToPageScales(out _, out double normalScale);
        return Math.Abs(span.FontSize) * normalScale;
    }

    private static char FirstArabicLetter(string text) {
        foreach (char value in text) {
            if (PdfArabicPaintedForms.IsArabicLetterOrForm(value)) return value;
        }
        return '\0';
    }

    private static bool IsLam(char value) => value == '\u0644' || value >= '\uFEDD' && value <= '\uFEE0';

    private static bool IsAlef(char value) =>
        value is '\u0622' or '\u0623' or '\u0625' or '\u0627' or '\u0671' || value >= '\uFE81' && value <= '\uFE84' ||
        value is '\uFE87' or '\uFE88' or '\uFE8D' or '\uFE8E';
}
