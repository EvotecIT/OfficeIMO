namespace OfficeIMO.Drawing;

internal sealed partial class OfficeRasterCanvas {
    private void FillTextContours(IReadOnlyList<List<OfficePoint>> contours, OfficeColor color, double boldOffset = 0D) {
        var painted = TransformPositionedGlyphContours(contours);
        if (boldOffset == 0D) {
            if (_textInkObserver != null) { if (color.A != 0) ReportTextInk(painted, color); }
            else if (color.A != 0) FillDisjointContourGroups(painted, OfficeFillRule.NonZero, SolidPaint(color));
            return;
        }
        // Synthetic bold is part of the glyph, so its offset precedes the glyph
        // transform too. The separate outline pen remains in destination units.
        FillTextContourUnion(painted, TransformPositionedGlyphContours(contours, boldOffset), color);
    }

    private void FillTextContourUnion(IReadOnlyList<List<OfficePoint>> contours, IReadOnlyList<List<OfficePoint>> shifted, OfficeColor color) {
        if (_textInkObserver != null) {
            if (color.A == 0) return;
            // Both outlines wind the same way, so one non-zero shape is their union.
            var union = new List<List<OfficePoint>>(contours.Count + shifted.Count);
            union.AddRange(contours);
            union.AddRange(shifted);
            ReportTextInk(union, color);
        } else FillDisjointContourGroups(contours, OfficeFillRule.NonZero, SolidPaint(color), shifted);
    }
}
