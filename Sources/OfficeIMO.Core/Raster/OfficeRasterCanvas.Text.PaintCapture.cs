namespace OfficeIMO.Drawing;

internal sealed partial class OfficeRasterCanvas {
    private bool _capturesTextPaint;
    private bool _capturedShapingFallback;
    private bool _capturedIncompleteShaping;
    private OfficeColor _textInkColor;
    private Action<IReadOnlyList<List<OfficePoint>>, OfficeColor>? _textStrokeObserver;
    private OfficeRasterCanvas? _managedShapingCanvas;

    /// <summary>The rich text segment whose text is being painted, when its paint is captured.</summary>
    internal OfficeRichTextSegment? CapturedTextSegment { get; private set; }

    /// <summary>Whether the captured vertical text was stacked, because no shaper placed it. Stacked text isn't clipped to its frame.</summary>
    internal bool CapturedVerticalFallback { get; private set; }

    /// <summary>
    /// Reports what <paramref name="paint"/> would paint for text, in paint order and canvas units: glyphs, color glyph layers,
    /// decorations, tab leaders and highlights with their colors, and outlines to stroke. Only the registered fonts are used.
    /// </summary>
    /// <returns>
    /// <see langword="false"/> when some of the text has no outline (a font that isn't registered, a picture glyph) or needs
    /// script shaping that wasn't available. What was reported until then is incomplete.
    /// </returns>
    internal bool TryCaptureTextPaint(Action paint, Action<IReadOnlyList<List<OfficePoint>>, OfficeColor> fill,
        Action<IReadOnlyList<List<OfficePoint>>, OfficeColor> stroke, out bool approximatedShaping) {
        bool complete = true;
        _capturesTextPaint = true;
        _capturedShapingFallback = _capturedIncompleteShaping = CapturedVerticalFallback = false;
        _textStrokeObserver = stroke;
        try {
            using var cffScope = PushCffExecutionScope();
            CaptureTextOutlines(paint, contours => {
                if (contours == null || _capturedIncompleteShaping) complete = false;
                else if (complete) fill(contours, _textInkColor);
            });
        } finally {
            _capturesTextPaint = false;
            _textStrokeObserver = null;
        }
        approximatedShaping = _capturedShapingFallback;
        return complete && !_capturedIncompleteShaping;
    }

    /// <summary>The same canvas with the built-in shaper, for text that needs one when the caller supplied none.</summary>
    internal OfficeRasterCanvas WithManagedTextShaping() {
        if (_textShapingProvider != null) return this;
        if (_managedShapingCanvas == null) {
            _managedShapingCanvas = WithTextShapingProfile(OfficeManagedTextShapingProvider.Instance, null);
            _managedShapingCanvas.ShareCffOperationBudget(this);
        }
        return _managedShapingCanvas;
    }

    internal IDisposable? PushCapturedTextSegment(OfficeRichTextSegment segment) =>
        _capturesTextPaint ? new CapturedSegmentScope(this, segment) : null;

    /// <summary>Fills a shape that belongs to a text block, such as a highlight.</summary>
    internal void FillTextShape(IReadOnlyList<IReadOnlyList<OfficePoint>> contours, OfficeColor color) {
        if (!_capturesTextPaint) {
            FillContourPaint(contours, OfficeFillRule.NonZero, SolidPaint(color));
            return;
        }
        if (color.A == 0) return;
        var copy = new List<List<OfficePoint>>(contours.Count);
        foreach (IReadOnlyList<OfficePoint> contour in contours) copy.Add(new List<OfficePoint>(contour));
        ReportTextInk(copy, color);
    }

    internal bool CapturesTextPaint => _capturesTextPaint;

    private void ReportTextStroke(IReadOnlyList<List<OfficePoint>> contours, OfficeColor color) {
        if (_textInkPlacement is { } placement) contours = PlaceTextContours(contours, placement);
        _textStrokeObserver!(contours, color);
    }

    private List<List<OfficePoint>> PlaceTextContours(IReadOnlyList<List<OfficePoint>> contours, OfficeTransform placement) {
        var placed = new List<List<OfficePoint>>(contours.Count);
        foreach (List<OfficePoint> contour in contours) {
            _cancellationToken.ThrowIfCancellationRequested();
            var points = new List<OfficePoint>(contour.Count);
            foreach (OfficePoint point in contour) points.Add(placement.TransformPoint(point));
            placed.Add(points);
        }
        return placed;
    }

    private sealed class CapturedSegmentScope : IDisposable {
        private readonly OfficeRasterCanvas _canvas;
        internal CapturedSegmentScope(OfficeRasterCanvas canvas, OfficeRichTextSegment segment) {
            _canvas = canvas;
            canvas.CapturedTextSegment = segment;
        }
        public void Dispose() => _canvas.CapturedTextSegment = null;
    }
}
