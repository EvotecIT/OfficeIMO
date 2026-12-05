namespace OfficeIMO.Drawing;

internal sealed partial class OfficeRasterCanvas {
    private void FillTextContours(IReadOnlyList<List<OfficePoint>> contours, OfficeColor color, double boldOffset = 0D) {
        var painted = TransformPositionedGlyphContours(contours);
        if (boldOffset == 0D) {
            if (_textInkObserver != null) { if (color.A != 0) _textInkObserver(painted); }
            else if (color.A != 0) FillDisjointContourGroups(painted, OfficeFillRule.NonZero, SolidPaint(color));
            return;
        }
        // Synthetic bold is part of the glyph, so its offset precedes the glyph
        // transform too. The separate outline pen remains in destination units.
        FillTextContourUnion(painted, TransformPositionedGlyphContours(contours, boldOffset), color);
    }

    private void FillTextContourUnion(IReadOnlyList<List<OfficePoint>> contours, IReadOnlyList<List<OfficePoint>> shifted, OfficeColor color) {
        if (_textInkObserver != null) {
            if (color.A != 0) { _textInkObserver(contours); _textInkObserver(shifted); }
        } else FillDisjointContourGroups(contours, OfficeFillRule.NonZero, SolidPaint(color), shifted);
    }
}
