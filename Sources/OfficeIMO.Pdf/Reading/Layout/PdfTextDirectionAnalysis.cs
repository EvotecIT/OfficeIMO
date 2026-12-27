using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal static class PdfTextDirectionAnalysis {
    internal static T[] RestoreLogicalFragmentOrder<T>(IReadOnlyList<T> visualFragments,
        Func<T, string> getText, PdfReadingDirection direction, System.Threading.CancellationToken token = default) {
        if (direction != PdfReadingDirection.RightToLeft && !HasRightToLeftFragment(visualFragments, getText, token)) {
            // A left-to-right base with no right-to-left fragment resolves every fragment left to right,
            // which keeps the visual order; skip the bidi resolution and its buffers.
            var ordered = new T[visualFragments.Count];
            for (int index = 0; index < ordered.Length; index++) ordered[index] = visualFragments[index];
            return ordered;
        }
        return OfficeBidiTextResolver.RestoreLogicalFragmentOrder(visualFragments, getText,
            direction == PdfReadingDirection.RightToLeft ? OfficeTextDirection.RightToLeft : OfficeTextDirection.LeftToRight, token);
    }

    internal static bool HasRightToLeftFragment<T>(IReadOnlyList<T> fragments, Func<T, string> getText,
        System.Threading.CancellationToken token) {
        for (int index = 0; index < fragments.Count; index++) {
            if ((index & 255) == 0) token.ThrowIfCancellationRequested();
            string text = getText(fragments[index]);
            if (text is "\u061C" or "\u200F" ||
                OfficeTextElements.ResolveBaseDirection(text) == OfficeTextDirection.RightToLeft) return true;
        }
        return false;
    }

    internal static PdfReadingDirection Resolve(
        PdfReadingDirection requested,
        IEnumerable<string> textInSourceOrder) {
        if (requested != PdfReadingDirection.Auto) return requested;
        foreach (string text in textInSourceOrder) {
            OfficeTextDirection direction = OfficeTextElements.ResolveBaseDirection(text);
            if (direction == OfficeTextDirection.RightToLeft) return PdfReadingDirection.RightToLeft;
            if (direction == OfficeTextDirection.LeftToRight) return PdfReadingDirection.LeftToRight;
        }
        return PdfReadingDirection.LeftToRight;
    }

    /// <summary>
    /// Resolves the direction of the first strongly directional span in source order
    /// (content order, then paint order, then list position) without sorting the spans.
    /// </summary>
    internal static PdfReadingDirection ResolveInSourceOrder(
        PdfReadingDirection requested,
        IReadOnlyList<PdfTextSpan> spans) {
        if (requested != PdfReadingDirection.Auto) return requested;
        PdfTextSpan? first = null;
        OfficeTextDirection firstDirection = OfficeTextDirection.Auto;
        FindFirstStrongInSourceOrder(spans, ref first, ref firstDirection);
        var painted = new PaintedDirection();
        for (int index = 0; index < spans.Count; index++) painted.Add(spans[index]);
        return painted.Resolve(ToReadingDirection(firstDirection));
    }

    /// <summary>
    /// <see cref="ResolveInSourceOrder(PdfReadingDirection, IReadOnlyList{PdfTextSpan})"/> for the spans of several
    /// lists read one after another, without joining them.
    /// </summary>
    internal static PdfReadingDirection ResolveInSourceOrder<TSource>(IReadOnlyList<TSource> sources,
        Func<TSource, IReadOnlyList<PdfTextSpan>> spans) {
        PdfTextSpan? first = null;
        OfficeTextDirection firstDirection = OfficeTextDirection.Auto;
        for (int index = 0; index < sources.Count; index++) {
            FindFirstStrongInSourceOrder(spans(sources[index]), ref first, ref firstDirection);
        }
        var painted = new PaintedDirection();
        for (int index = 0; index < sources.Count; index++) {
            foreach (PdfTextSpan span in spans(sources[index])) painted.Add(span);
        }
        return painted.Resolve(ToReadingDirection(firstDirection));
    }

    private static void FindFirstStrongInSourceOrder(IReadOnlyList<PdfTextSpan> spans,
        ref PdfTextSpan? first, ref OfficeTextDirection firstDirection) {
        for (int index = 0; index < spans.Count; index++) {
            PdfTextSpan span = spans[index];
            if (first != null && CompareSourceOrder(span, first) >= 0) continue;
            OfficeTextDirection direction = OfficeTextElements.ResolveBaseDirection(span.Text);
            if (direction is not (OfficeTextDirection.RightToLeft or OfficeTextDirection.LeftToRight)) continue;
            first = span;
            firstDirection = direction;
        }
    }

    private static PdfReadingDirection ToReadingDirection(OfficeTextDirection direction) =>
        direction == OfficeTextDirection.RightToLeft
            ? PdfReadingDirection.RightToLeft
            : PdfReadingDirection.LeftToRight;

    /// <summary>Orders spans by content order key (missing keys first), then paint order.</summary>
    internal static int CompareSourceOrder(PdfTextSpan left, PdfTextSpan right) {
        int key = Comparer<PdfContentOrderKey?>.Default.Compare(left.ContentOrderKey, right.ContentOrderKey);
        return key != 0 ? key : left.PaintOrder.CompareTo(right.PaintOrder);
    }

    /// <summary>The logical text of a run. Only right-to-left runs painted from left to right are in another order.</summary>
    internal static string GetLogicalText(PdfTextSpan run, PdfReadingDirection? lineDirection = null) =>
        run.VisualGlyphLengths is null ? run.Text : new VisualRunReader(run, lineDirection).Read(0, run.Text.Length);

    /// <summary>Reads parts of a run painted from left to right in logical order, each part after the previous one.</summary>
    internal sealed class VisualRunReader {
        private readonly string _text;
        private readonly IReadOnlyList<int> _glyphLengths;
        private readonly OfficeTextDirection _direction;
        private int _glyph;
        private int _offset;

        internal VisualRunReader(PdfTextSpan run, PdfReadingDirection? lineDirection = null) {
            _text = run.Text;
            _glyphLengths = run.VisualGlyphLengths!;
            _direction = lineDirection is { } direction ? ToTextDirection(direction) : GetDominantDirection(_text);
        }

        internal string Read(int start, int length) {
            var glyphs = new List<string>(length);
            for (; _glyph < _glyphLengths.Count && _offset < start + length; _glyph++) {
                int glyphStart = Math.Max(start, _offset);
                _offset += _glyphLengths[_glyph];
                int glyphEnd = Math.Min(start + length, _offset);
                if (glyphEnd > glyphStart) glyphs.Add(_text.Substring(glyphStart, glyphEnd - glyphStart));
            }
            return OfficeBidiTextResolver.RestoreLogicalGlyphText(glyphs, _direction);
        }
    }

    /// <summary>
    /// The direction of text painted glyph after glyph from left to right. Its first letter says nothing about it,
    /// because that letter ends a right-to-left line, so the direction of most words decides. With as many words of each
    /// direction the first one does: a label before one right-to-left word reads from the left.
    /// </summary>
    internal struct PaintedDirection {
        private PdfTextSpan? _previousRightToLeft;
        private bool _isPaintedLeftToRight;
        private int _leftToRight;
        private int _rightToLeft;

        internal void Add(PdfTextSpan span) {
            CountWords(span.Text, out int leftToRight, out int rightToLeft);
            _leftToRight += leftToRight;
            _rightToLeft += rightToLeft;
            if (span.HasActualText || rightToLeft == 0) {
                if (span.Text != " ") _previousRightToLeft = null;
                return;
            }
            _isPaintedLeftToRight |= span.VisualGlyphLengths is not null ||
                _previousRightToLeft is { } previous && Continues(previous, span);
            _previousRightToLeft = span;
        }

        internal readonly PdfReadingDirection Resolve(PdfReadingDirection sourceDirection) =>
            !_isPaintedLeftToRight ? sourceDirection
                : _rightToLeft == _leftToRight ? sourceDirection
                : _rightToLeft > _leftToRight ? PdfReadingDirection.RightToLeft : PdfReadingDirection.LeftToRight;

        private static bool Continues(PdfTextSpan previous, PdfTextSpan span) {
            double size = Math.Max(previous.FontSize, span.FontSize);
            return CompareSourceOrder(previous, span) <= 0 && previous.PaintOrder <= span.PaintOrder &&
                Math.Abs(previous.RotationDegrees - span.RotationDegrees) <= 0.5D &&
                FollowsOnBaseline(previous, span, size);
        }

        private static bool FollowsOnBaseline(PdfTextSpan previous, PdfTextSpan span, double size) {
            double radians = span.RotationDegrees * Math.PI / 180D;
            double dx = span.X - previous.X, dy = span.Y - previous.Y;
            double along = dx * Math.Cos(radians) + dy * Math.Sin(radians);
            double across = dy * Math.Cos(radians) - dx * Math.Sin(radians);
            return Math.Abs(across) <= size * 0.1D && along > 0D && along - previous.Advance <= size;
        }
    }

    private static OfficeTextDirection GetDominantDirection(string text) {
        CountWords(text, out int leftToRight, out int rightToLeft);
        if (rightToLeft == leftToRight) return OfficeTextElements.ResolveBaseDirection(text);
        return rightToLeft > leftToRight ? OfficeTextDirection.RightToLeft : OfficeTextDirection.LeftToRight;
    }

    private static void CountWords(string text, out int leftToRight, out int rightToLeft) {
        leftToRight = 0;
        rightToLeft = 0;
        OfficeTextDirection word = OfficeTextDirection.Auto;
        for (int index = 0; index < text.Length; index += char.IsSurrogatePair(text, index) ? 2 : 1) {
            if (!char.IsLetter(text, index)) {
                if (char.IsWhiteSpace(text[index])) word = OfficeTextDirection.Auto;
                continue;
            }
            OfficeTextDirection direction = OfficeUnicodeTextData.GetBidiClass(PdfUnicodeScalarAnalysis.ScalarAt(text, index))
                is OfficeBidiClass.R or OfficeBidiClass.AL ? OfficeTextDirection.RightToLeft : OfficeTextDirection.LeftToRight;
            if (direction == word) continue;
            word = direction;
            if (direction == OfficeTextDirection.RightToLeft) rightToLeft++;
            else leftToRight++;
        }
    }

    private static OfficeTextDirection ToTextDirection(PdfReadingDirection direction) =>
        direction == PdfReadingDirection.RightToLeft ? OfficeTextDirection.RightToLeft : OfficeTextDirection.LeftToRight;
}
