using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

public sealed partial class PdfTextSpan {
    /// <summary>
    /// Creates a filled, visible span for plain text extraction, which reads its text, position and scale but no
    /// glyph, paint, decoding or restamping evidence. The style of <paramref name="previous"/> is shared when it matches,
    /// and <paramref name="buffer"/> supplies a span of an earlier page when it has one.
    /// </summary>
    internal static PdfTextSpan CreatePlain(PlainBuffer? buffer, PdfTextSpan? previous, string text, string fontResource, PdfFontResource font,
        double fontSize, OfficeColor color, in Matrix2D textToPage, double x, double y, double advance, double rotationDegrees,
        PdfPageClipPath? clipPath, double paintOrder, int logicalLineBreaksBefore, bool logicalLeadingSpace, bool logicalTrailingSpace,
        PdfContentOrderKey? contentOrderKey, PdfContentOrderKey? textObjectOrderKey, int? markedContentId, bool glyphSequenceProgressesLeftToRight) {
        TextStyle style = previous is not null && previous._style.MatchesPlain(fontResource, font, fontSize, color, in textToPage)
            ? previous._style
            : TextStyle.CreatePlain(fontResource, font, fontSize, color, in textToPage);
        PdfTextSpan span = buffer?.Take() ?? new PdfTextSpan(style);
        int flags = VisibleFlag | CanScaleAggregateAdvanceFlag | TextToPageTransformFlag;
        if (logicalLeadingSpace) flags |= LogicalLeadingSpaceFlag;
        if (logicalTrailingSpace) flags |= LogicalTrailingSpaceFlag;
        if (glyphSequenceProgressesLeftToRight) flags |= GlyphSequenceLeftToRightFlag;
        if (markedContentId is int mcid) {
            span._markedContentId = mcid;
            flags |= MarkedContentIdFlag;
        }
        span._flags = flags;
        span._style = style;
        span.RunId = PdfRunIds.Next();
        span.Text = text;
        span.RestampText = text;
        span.FontSize = fontSize;
        span.X = x;
        span.Y = y;
        span.Advance = advance;
        if (BitConverter.DoubleToInt64Bits(rotationDegrees) != 0L) span.Rare.RotationDegrees = rotationDegrees;
        span.ClipPath = clipPath;
        span.PaintOrder = paintOrder;
        span.LogicalLineBreaksBefore = logicalLineBreaksBefore;
        span.ContentOrderKey = contentOrderKey;
        span.TextObjectOrderKey = textObjectOrderKey;
        return span;
    }

    private PdfTextSpan(TextStyle style) {
        _style = style;
        Text = string.Empty;
        RestampText = string.Empty;
    }

    /// <summary>
    /// The spans of a page whose text is returned as a string. No caller sees them, so the plain ones are filled again
    /// for the next page instead of being allocated for every run.
    /// </summary>
    internal sealed class PlainBuffer : List<PdfTextSpan> {
        private const int MaximumPooledSpans = 512;
        [ThreadStatic] private static PlainBuffer? t_pooled;

        private readonly List<PdfTextSpan> _reusable = new List<PdfTextSpan>();
        private int _used;

        internal static PlainBuffer Rent() {
            PlainBuffer buffer = t_pooled ?? new PlainBuffer();
            t_pooled = null;
            return buffer;
        }

        /// <summary>Releases what the spans hold of the page and keeps the buffer for the thread's next page.</summary>
        internal static void Return(PlainBuffer buffer) {
            for (int index = 0; index < buffer._used; index++) {
                PdfTextSpan span = buffer._reusable[index];
                span._style = TextStyle.Released;
                span._rare = null;
                span._flags = 0;
                span.Text = string.Empty;
                span.RestampText = string.Empty;
                span.ClipPath = null;
                span.ContentOrderKey = null;
                span.TextObjectOrderKey = null;
            }
            buffer._used = 0;
            buffer.Clear();
            if (buffer.Capacity > MaximumPooledSpans * 4) buffer.Capacity = MaximumPooledSpans;
            t_pooled = buffer;
        }

        internal PdfTextSpan? Take() {
            if (_used < _reusable.Count) return _reusable[_used++];
            if (_used >= MaximumPooledSpans) return null;
            var span = new PdfTextSpan(TextStyle.Released);
            _reusable.Add(span);
            _used++;
            return span;
        }
    }
}
