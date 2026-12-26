namespace OfficeIMO.Pdf;

internal sealed partial class ContentStreamBuilder {
    private OfficeColor _paintFillColor = OfficeColor.Black;

    private const double OutlineStrokeWidth = 0.25D;

    /// <summary>Scales the synthetic-bold stroke, also of the ordinary glyphs painted beside color artwork.</summary>
    internal double SyntheticBoldScale { get; set; } = 1D;

    internal static double SyntheticBoldStrokeWidth(double size) => size / 24D;

    private void ApplySyntheticWeight(double size, bool bold) {
        if (bold) {
            BeginStrokedTextScope();
            TextRenderingMode(2);
            LineWidth(SyntheticBoldStrokeWidth(size) * SyntheticBoldScale);
            LineJoin(1);
            StrokeDash();
            StrokeColor(_paintFillColor);
        } else if (T._syntheticBold) {
            TextRenderingMode(0);
        }
        T._syntheticBold = bold;
    }

    private void BeginStrokedTextScope() {
        if (!T._inText) throw new InvalidOperationException("Stroked text requires a text object.");
        if (T._syntheticWeightScope) return;
        // The need for synthesis may first appear halfway through a rich
        // paragraph. Scope its entire text object, including already written
        // runs, so stroke width, join and colour cannot leak into later paint.
        // StringBuilder.Insert splits a large chunk, and a page builder then re-joins
        // its chunks when it is cleared. Rewriting the short tail keeps one chunk.
        string textObject = _sb.ToString(T._textObjectStart, _sb.Length - T._textObjectStart);
        _sb.Length = T._textObjectStart;
        _sb.Append("q\n").Append(textObject);
        if (T._showStart >= T._textObjectStart) T._showStart += 2;
        if (T._showEnd >= T._textObjectStart) T._showEnd += 2;
        if (T._lastNumberStart >= T._textObjectStart) T._lastNumberStart += 2;
        if (T._ownedLength >= T._textObjectStart) T._ownedLength += 2;
        T._syntheticWeightScope = true;
    }

    /// <summary>Draws the following glyphs as hollow contours in the current fill color, or filled again.</summary>
    internal ContentStreamBuilder TextOutline(bool outline) {
        if (T._outlined == outline) return this;
        BreakTextRun();
        T._outlined = outline;
        if (!outline) {
            TextRenderingMode(0);
            if (T._syntheticBold) ApplySyntheticWeight(T._fontSize, bold: true);
            return this;
        }
        BeginStrokedTextScope();
        TextRenderingMode(1);
        LineWidth(OutlineStrokeWidth);
        LineJoin(1);
        StrokeDash();
        return StrokeColor(_paintFillColor);
    }
}
