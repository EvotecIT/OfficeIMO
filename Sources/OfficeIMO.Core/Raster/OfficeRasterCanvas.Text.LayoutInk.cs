namespace OfficeIMO.Drawing;

internal sealed partial class OfficeRasterCanvas {
    // Installed only on the inspection canvas. Null contours mean the painter
    // fell back to stroke text without a measurable font outline.
    private Action<IReadOnlyList<List<OfficePoint>>?>? _textInkObserver;
    private Action<int>? _textInkLayoutWork;
    private bool _capturesPaintedDecorations;
    private OfficeTransform? _textInkPlacement;

    /// <summary>Whether text painters report outlines as they would be painted, instead of painting them.</summary>
    internal bool CapturesTextOutlines => _textInkObserver != null && _capturesPaintedDecorations;

    /// <summary>
    /// Places the outlines reported by <paramref name="paint"/>. Used where painting goes through an intermediate layer, which
    /// a capture doesn't need.
    /// </summary>
    internal void CapturePlacedTextOutlines(OfficeTransform placement, Action paint) {
        var previous = _textInkPlacement;
        _textInkPlacement = previous.HasValue ? placement.Then(previous.Value) : placement;
        try { paint(); } finally { _textInkPlacement = previous; }
    }

    private void ReportTextInk(IReadOnlyList<List<OfficePoint>>? contours, OfficeColor color) {
        if (contours != null && _textInkPlacement is { } placement) contours = PlaceTextContours(contours, placement);
        _textInkColor = color;
        _textInkObserver!(contours);
    }

    /// <summary>
    /// Reports the glyph contours that <paramref name="paint"/> would fill, in canvas units, instead of painting them.
    /// The observer receives null for a run without a font outline.
    /// </summary>
    internal void CaptureTextOutlines(Action paint, Action<IReadOnlyList<List<OfficePoint>>?> observer) {
        var previous = _textInkObserver;
        bool previousDecorations = _capturesPaintedDecorations;
        _textInkObserver = observer;
        _capturesPaintedDecorations = true;
        try { paint(); } finally { _textInkObserver = previous; _capturesPaintedDecorations = previousDecorations; }
    }

    // Decorations retain the inspection contract's conservative stroke envelope.
    private bool InspectTextDecoration(double x, double width, double y, double fontHeight,
        OfficeTextDecorationStyle style, double rotationRadians, double rotationCenterX, double rotationCenterY,
        bool flipHorizontal, bool flipVertical) {
        if (_textInkObserver == null || _capturesPaintedDecorations) return false;
        double thickness = Math.Max(1D, fontHeight / 16D) * OfficeTextDecorationStyles.ThicknessScale(style);
        style = OfficeTextDecorationStyles.Pattern(style);
        double extent = thickness / 2D + (style == OfficeTextDecorationStyle.Wavy ? Math.Max(1D, thickness)
            : style == OfficeTextDecorationStyle.Double ? Math.Max(2D, thickness * 1.8D) / 2D : 0D);
        var contour = new List<OfficePoint> {
            new OfficePoint(x - thickness / 2D, y - extent), new OfficePoint(x + width + thickness / 2D, y - extent),
            new OfficePoint(x + width + thickness / 2D, y + extent), new OfficePoint(x - thickness / 2D, y + extent)
        };
        for (int i = 0; i < contour.Count; i++) contour[i] = TransformFramePoint(contour[i], rotationRadians,
            rotationCenterX, rotationCenterY, flipHorizontal, flipVertical);
        _textInkObserver(new[] { contour });
        return true;
    }

    /// <summary>
    /// Reports the outline of a decoration line instead of painting it, when outlines are captured. The line has a width, and
    /// dashes of the given lengths when there are any; its ends reach half its thickness further, as painted.
    /// </summary>
    private bool CaptureDecorationLine(OfficePoint start, OfficePoint end, OfficeColor color, double thickness, double dash = 0D, double gap = 0D) {
        if (_textInkObserver == null || !_capturesPaintedDecorations) return false;
        double length = Math.Sqrt((end.X - start.X) * (end.X - start.X) + (end.Y - start.Y) * (end.Y - start.Y));
        if (length <= 0D || color.A == 0) return true;
        double alongX = (end.X - start.X) / length, alongY = (end.Y - start.Y) / length, half = thickness / 2D;
        double step = dash > 0D ? dash + gap : length;
        var contours = new List<List<OfficePoint>>();
        for (int index = 0; index * step < length; index++) {
            _cancellationToken.ThrowIfCancellationRequested();
            double from = index * step - half, to = Math.Min(length, index * step + (dash > 0D ? dash : length)) + half;
            OfficePoint At(double along, double across) => new(start.X + alongX * along - alongY * across, start.Y + alongY * along + alongX * across);
            contours.Add(new List<OfficePoint> { At(from, -half), At(to, -half), At(to, half), At(from, half) });
        }
        ReportTextInk(contours, color);
        return true;
    }

    /// <summary>Reports the outline of a wavy decoration as one shape instead of painting it, when outlines are captured.</summary>
    private bool CaptureDecorationWave(IReadOnlyList<OfficePoint> points, OfficeColor color, double thickness) {
        if (_textInkObserver == null || !_capturesPaintedDecorations) return false;
        var contour = new List<OfficePoint>(points.Count * 2);
        for (int side = -1; side <= 1; side += 2)
            for (int step = 0; step < points.Count; step++) {
                int index = side < 0 ? step : points.Count - 1 - step;
                OfficePoint before = points[Math.Max(0, index - 1)], after = points[Math.Min(points.Count - 1, index + 1)];
                double x = after.X - before.X, y = after.Y - before.Y, length = Math.Sqrt(x * x + y * y);
                if (length <= 0D) continue;
                double offset = side * thickness / 2D / length;
                contour.Add(new OfficePoint(points[index].X - y * offset, points[index].Y + x * offset));
            }
        ReportTextInk(new[] { contour }, color);
        return true;
    }

    private void InspectLaidOutTextInk(Action paint, OfficeTransform placement,
        IReadOnlyList<OfficeTextInkClip> clips, Action charge,
        Action<(double Left, double Top, double Right, double Bottom, bool HasInk, bool IsMeasured, bool IsClipped), string?> report) {
        var previous = _textInkObserver;
        var previousLayoutWork = _textInkLayoutWork;
        bool previousDecorations = _capturesPaintedDecorations;
        _capturesPaintedDecorations = false;
        long layoutWork = 1_000_000;
        _textInkLayoutWork = length => {
            charge();
            if ((layoutWork -= length) < 0) throw new NotSupportedException("Text ink ellipsis measurement exceeds its character-work limit.");
        };
        long clipWork = 4_000_000;
        _textInkObserver = contours => {
            charge();
            if (contours == null) {
                report((0D, 0D, 0D, 0D, false, false, false), "Laid-out drawing text uses an unresolved font.");
                return;
            }
            bool clipped = false;
            var prepared = new List<List<OfficePoint>>(contours.Count);
            foreach (var contour in contours) {
                _cancellationToken.ThrowIfCancellationRequested();
                if ((clipWork -= contour.Count) < 0) throw new NotSupportedException("Laid-out text contour preparation exceeds its work limit.");
                var transformed = new List<OfficePoint>(contour.Count);
                foreach (var point in contour) transformed.Add(placement.TransformPoint(point));
                foreach (var clip in clips) if (clip.FilledContours == null)
                    transformed = clip.Apply(transformed, ref clipped, ref clipWork, _cancellationToken);
                prepared.Add(transformed);
            }
            var bounds = MeasureFilledContourBounds(prepared, OfficeFillRule.NonZero, clips);
            bounds.IsClipped |= clipped;
            report(bounds, bounds.IsMeasured ? null : "Laid-out drawing text exceeds supported contour geometry.");
        };
        try { paint(); } finally { _textInkObserver = previous; _textInkLayoutWork = previousLayoutWork; _capturesPaintedDecorations = previousDecorations; }
    }
}
