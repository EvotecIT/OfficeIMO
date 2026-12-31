#if NET8_0_OR_GREATER
using System.Buffers;
#endif

namespace OfficeIMO.Drawing;

/// <summary>
/// Dependency-free drawing canvas for an <see cref="OfficeRasterImage"/>.
/// </summary>
internal sealed partial class OfficeRasterCanvas {
    private const int AntiAliasSamples = 3;
    private const int MaximumContourCoverageTileWidth = 8192;
    private const double MinimumDashSegmentAdvance = 1E-9D;
    private const double MinimumRasterDashLength = 0.25D;
    private static readonly Lazy<OfficeTrueTypeFont?> DefaultFont = new Lazy<OfficeTrueTypeFont?>(OfficeTrueTypeFont.LoadDefaultOrNull);
    private readonly OfficeRasterImage? _image;
    private readonly OfficeRasterRenderTarget? _target;
    private readonly OfficeTrueTypeFont? _font;
    private readonly OfficeFontFaceCollection? _fonts;
    private readonly bool _scopedFontResolutionOnly;
    private readonly IOfficeTextShapingProvider? _textShapingProvider;
    private readonly string? _textShapingLanguage;
    private readonly ICollection<OfficeDiagnostic>? _diagnosticSink;
    private readonly string? _diagnosticSource;
    private readonly System.Threading.CancellationToken _cancellationToken;
    private bool _reportedBoundedTextShapingFallback;
    private bool _reportedIncompleteTextShapingFallback;
    private int CoverageSamples => _target != null && _target.Supersampling > 1 ? 1 : AntiAliasSamples;

    private static bool IsFinite(double value) => !double.IsNaN(value) && !double.IsInfinity(value);

    /// <summary>
    /// Creates a canvas over the supplied image.
    /// </summary>
    public OfficeRasterCanvas(
        OfficeRasterImage image,
        OfficeTrueTypeFont? font = null,
        OfficeFontFaceCollection? fonts = null)
        : this(
            image,
            font,
            fonts,
            textShapingProvider: null,
            textShapingLanguage: null,
            diagnosticSink: null,
            diagnosticSource: null,
            cancellationToken: default) {
    }

    /// <summary>Creates a canvas with complex-text shaping and fidelity diagnostics.</summary>
    public OfficeRasterCanvas(
        OfficeRasterImage image,
        OfficeTrueTypeFont? font,
        OfficeFontFaceCollection? fonts,
        IOfficeTextShapingProvider? textShapingProvider = null,
        string? textShapingLanguage = null,
        ICollection<OfficeDiagnostic>? diagnosticSink = null,
        string? diagnosticSource = null,
        System.Threading.CancellationToken cancellationToken = default,
        bool shareFonts = false) {
        _image = image ?? throw new ArgumentNullException(nameof(image));
        _font = font ?? DefaultFont.Value;
        _fonts = shareFonts ? fonts : fonts?.Clone();
        _textShapingProvider = textShapingProvider;
        _textShapingLanguage = NormalizeTextShapingLanguage(textShapingLanguage);
        _diagnosticSink = diagnosticSink;
        _diagnosticSource = diagnosticSource;
        _cancellationToken = cancellationToken;
    }

    /// <summary>
    /// Creates a canvas over the supplied supersampled render target.
    /// </summary>
    public OfficeRasterCanvas(
        OfficeRasterRenderTarget target,
        OfficeTrueTypeFont? font = null,
        OfficeFontFaceCollection? fonts = null)
        : this(
            target,
            font,
            fonts,
            textShapingProvider: null,
            textShapingLanguage: null,
            diagnosticSink: null,
            diagnosticSource: null,
            cancellationToken: default) {
    }

    /// <summary>Creates a supersampled canvas with complex-text shaping and fidelity diagnostics.</summary>
    public OfficeRasterCanvas(
        OfficeRasterRenderTarget target,
        OfficeTrueTypeFont? font,
        OfficeFontFaceCollection? fonts,
        IOfficeTextShapingProvider? textShapingProvider = null,
        string? textShapingLanguage = null,
        ICollection<OfficeDiagnostic>? diagnosticSink = null,
        string? diagnosticSource = null,
        System.Threading.CancellationToken cancellationToken = default) {
        _target = target ?? throw new ArgumentNullException(nameof(target));
        _font = font ?? DefaultFont.Value;
        _fonts = fonts?.Clone();
        _textShapingProvider = textShapingProvider;
        _textShapingLanguage = NormalizeTextShapingLanguage(textShapingLanguage);
        _diagnosticSink = diagnosticSink;
        _diagnosticSource = diagnosticSource;
        _cancellationToken = cancellationToken;
    }

    private static string? NormalizeTextShapingLanguage(string? value) =>
        string.IsNullOrWhiteSpace(value) ? null : value!.Trim();

    /// <summary>Canvas width in pixels.</summary>
    public int Width => _image?.Width ?? _target!.RenderWidth;

    /// <summary>Canvas height in pixels.</summary>
    public int Height => _image?.Height ?? _target!.RenderHeight;

    internal IOfficeTextShapingProvider? TextShapingProvider => _textShapingProvider;

    internal string? TextShapingLanguage => _textShapingLanguage;

    internal OfficeTrueTypeFont? OutlineFont => _font;

    internal OfficeFontFaceCollection? Fonts => _fonts;

    internal System.Threading.CancellationToken CancellationToken => _cancellationToken;

    internal ICollection<OfficeDiagnostic>? DiagnosticSink => _diagnosticSink;

    internal string? DiagnosticSource => _diagnosticSource;

    /// <summary>Fills a rectangle.</summary>
    public void FillRectangle(double x, double y, double width, double height, OfficeColor color) {
        if (width <= 0D || height <= 0D || color.A == 0) return;
        FillPolygonCore(RectanglePoints(x, y, width, height), color);
    }

    /// <summary>Fills a rectangle with a linear gradient.</summary>
    public void FillLinearGradientRectangle(double x, double y, double width, double height, OfficeLinearGradient gradient) {
        ArgumentNullException.ThrowIfNull(gradient);
        if (width <= 0D || height <= 0D) return;
        FillPolygonCore(RectanglePoints(x, y, width, height), gradient);
    }

    /// <summary>Fills a rectangle with a radial gradient.</summary>
    public void FillRadialGradientRectangle(double x, double y, double width, double height, OfficeRadialGradient gradient) {
        ArgumentNullException.ThrowIfNull(gradient);
        if (width <= 0D || height <= 0D) return;
        FillPolygonCore(RectanglePoints(x, y, width, height), gradient);
    }

    /// <summary>Draws a rectangle outline.</summary>
    public void DrawRectangle(double x, double y, double width, double height, OfficeColor color, double thickness = 1D) {
        if (width <= 0D || height <= 0D) return;
        StrokePolyline(new[] { new OfficePoint(x, y), new OfficePoint(x + width, y), new OfficePoint(x + width, y + height), new OfficePoint(x, y + height) }, color, thickness, closed: true);
    }

    /// <summary>Fills an ellipse bounded by the supplied rectangle.</summary>
    public void FillEllipse(double x, double y, double width, double height, OfficeColor color) {
        if (width <= 0D || height <= 0D || color.A == 0) return;
        FillPolygonCore(OfficeCurveFlattening.Ellipse(x + width / 2D, y + height / 2D, width / 2D, height / 2D, 1D), color);
    }

    /// <summary>Draws an ellipse outline bounded by the supplied rectangle.</summary>
    public void DrawEllipse(double x, double y, double width, double height, OfficeColor color, double thickness = 1D) {
        if (width <= 0D || height <= 0D) return;
        StrokePolyline(OfficeCurveFlattening.Ellipse(x + width / 2D, y + height / 2D, width / 2D, height / 2D, 1D), color, thickness, closed: true);
    }

    /// <summary>Draws a filled and/or stroked ellipse using center/radius coordinates and optional rotation.</summary>
    public void DrawEllipse(
        double centerX,
        double centerY,
        double radiusX,
        double radiusY,
        OfficeColor fill,
        OfficeColor stroke,
        double thickness = 1D,
        double rotationDegrees = 0D,
        double rotationCenterX = 0D,
        double rotationCenterY = 0D) {
        if (radiusX <= 0D || radiusY <= 0D) return;
        var points = OfficeCurveFlattening.Ellipse(centerX, centerY, radiusX, radiusY, 1D);
        double radians = OfficeGeometry.DegreesToRadians(rotationDegrees);
        for (int i = 0; i < points.Count; i++) points[i] = OfficeGeometry.RotatePoint(points[i], rotationCenterX, rotationCenterY, radians);
        if (fill.A > 0) FillPolygonCore(points, fill);
        StrokePolyline(points, stroke, thickness, closed: true);
    }

    /// <summary>Draws a line segment.</summary>
    public void DrawLine(double x1, double y1, double x2, double y2, OfficeColor color, double thickness = 1D) {
        if (color.A == 0 || thickness <= 0D) {
            return;
        }

        DrawLineSegment(x1, y1, x2, y2, color, thickness);
    }

    /// <summary>Draws a dashed line segment.</summary>
    public void DrawDashedLine(double x1, double y1, double x2, double y2, OfficeColor color, double thickness = 1D, double dashLength = 6D, double gapLength = 4D) {
        if (!IsFinite(dashLength) || !IsFinite(gapLength) || dashLength <= 0D || gapLength < 0D) return;
        NormalizeRasterDashLengths(ref dashLength, ref gapLength);
        StrokePolyline(new[] { new OfficePoint(x1, y1), new OfficePoint(x2, y2) }, color, thickness, pattern: new[] { dashLength, gapLength });
    }

    /// <summary>Draws a line segment using a shared Office stroke dash style.</summary>
    public void DrawStyledLine(double x1, double y1, double x2, double y2, OfficeColor color, double thickness = 1D, OfficeStrokeDashStyle dashStyle = OfficeStrokeDashStyle.Solid) {
        if (dashStyle == OfficeStrokeDashStyle.Solid) {
            DrawLine(x1, y1, x2, y2, color, thickness);
            return;
        }

        DrawPatternedLine(x1, y1, x2, y2, color, thickness, dashStyle.GetDashPattern(thickness));
    }

    /// <summary>
    /// Draws two parallel line segments using a shared Office stroke dash style.
    /// </summary>
    /// <param name="x1">Source line start X coordinate.</param>
    /// <param name="y1">Source line start Y coordinate.</param>
    /// <param name="x2">Source line end X coordinate.</param>
    /// <param name="y2">Source line end Y coordinate.</param>
    /// <param name="color">Stroke color.</param>
    /// <param name="thickness">Stroke thickness.</param>
    /// <param name="separation">Distance between the two parallel line centers.</param>
    /// <param name="dashStyle">Stroke dash style.</param>
    public void DrawParallelStyledLine(double x1, double y1, double x2, double y2, OfficeColor color, double thickness, double separation, OfficeStrokeDashStyle dashStyle = OfficeStrokeDashStyle.Solid) {
        if (!OfficeGeometry.TryGetParallelLineOffsets(x1, y1, x2, y2, separation, out double offsetX, out double offsetY)) {
            return;
        }

        DrawStyledLine(x1 - offsetX, y1 - offsetY, x2 - offsetX, y2 - offsetY, color, thickness, dashStyle);
        DrawStyledLine(x1 + offsetX, y1 + offsetY, x2 + offsetX, y2 + offsetY, color, thickness, dashStyle);
    }

    /// <summary>Draws a line segment using an alternating dash and gap pattern.</summary>
    public void DrawPatternedLine(double x1, double y1, double x2, double y2, OfficeColor color, double thickness, IReadOnlyList<double>? dashPattern) {
        StrokePolyline(new[] { new OfficePoint(x1, y1), new OfficePoint(x2, y2) }, color, thickness, pattern: dashPattern);
    }

    /// <summary>Draws an elliptical arc using center/radius coordinates and optional rotation.</summary>
    public void DrawArc(
        double centerX,
        double centerY,
        double radiusX,
        double radiusY,
        double startDegrees,
        double endDegrees,
        OfficeColor color,
        double thickness = 1D,
        double rotationDegrees = 0D,
        double rotationCenterX = 0D,
        double rotationCenterY = 0D) {
        if (color.A == 0 || thickness <= 0D || radiusX <= 0D || radiusY <= 0D) return;
        double start = OfficeGeometry.DegreesToRadians(startDegrees), sweep = OfficeGeometry.DegreesToRadians(endDegrees - startDegrees);
        if (!IsFinite(sweep) || Math.Abs(sweep) <= 1E-9D) return;
        int segments = OfficeCurveFlattening.ArcSegments(Math.Max(radiusX, radiusY), sweep);
        double rotation = OfficeGeometry.DegreesToRadians(rotationDegrees);
        var points = new List<OfficePoint> { CreateArcStartPoint(centerX, centerY, radiusX, radiusY, start, rotation, rotationCenterX, rotationCenterY) };
        points.AddRange(OfficeGeometry.CreateEllipticalArcPoints(centerX, centerY, radiusX, radiusY, start, sweep, segments, rotation, rotationCenterX, rotationCenterY));
        StrokePolyline(points, color, thickness);
    }

    private void DrawLineSegment(double x1, double y1, double x2, double y2, OfficeColor color, double thickness) =>
        StrokePolyline(new[] { new OfficePoint(x1, y1), new OfficePoint(x2, y2) }, color, thickness);
    /// <summary>Fills a polygon.</summary>
    public void FillPolygon(IReadOnlyList<OfficePoint> points, OfficeColor color) {
        if (color.A == 0 || points == null || points.Count < 3) {
            return;
        }

        FillPolygonCore(points, color);
    }

    /// <summary>Fills a polygon with a linear gradient fitted to the polygon bounds.</summary>
    public void FillLinearGradientPolygon(IReadOnlyList<OfficePoint> points, OfficeLinearGradient gradient) {
        ArgumentNullException.ThrowIfNull(gradient);

        if (points == null || points.Count < 3) {
            return;
        }

        FillPolygonCore(points, gradient);
    }

    /// <summary>Fills a polygon with a radial gradient.</summary>
    public void FillRadialGradientPolygon(IReadOnlyList<OfficePoint> points, OfficeRadialGradient gradient) {
        ArgumentNullException.ThrowIfNull(points);

        ArgumentNullException.ThrowIfNull(gradient);

        if (points.Count < 3) {
            return;
        }

        FillPolygonCore(points, gradient);
    }

    /// <summary>Fills multiple polygon contours using the even-odd fill rule.</summary>
    public void FillPolygonsEvenOdd(IReadOnlyList<IReadOnlyList<OfficePoint>> contours, OfficeColor color) {
        if (color.A == 0 || contours == null || contours.Count == 0) {
            return;
        }

        FillContours(contours, color, OfficeFillRule.EvenOdd);
    }

    /// <summary>Fills multiple polygon contours using the non-zero winding fill rule.</summary>
    public void FillPolygonsNonZero(IReadOnlyList<IReadOnlyList<OfficePoint>> contours, OfficeColor color) {
        if (color.A == 0 || contours == null || contours.Count == 0) {
            return;
        }

        FillContours(contours, color, OfficeFillRule.NonZero);
    }

    /// <summary>Strokes a polygon outline.</summary>
    public void DrawPolygon(IReadOnlyList<OfficePoint> points, OfficeColor color, double thickness = 1D) {
        if (color.A == 0 || points == null || points.Count < 2) {
            return;
        }

        StrokePolyline(points, color, thickness, closed: points.Count > 2);
    }
    /// <summary>Draws an image scaled into the supplied rectangle, snapshotting it when it is also the canvas image.</summary>
    public void DrawImage(OfficeRasterImage image, double x, double y, double width, double height) {
        DrawImage(
            image,
            x,
            y,
            width,
            height,
            sourceLeft: 0D,
            sourceTop: 0D,
            sourceWidth: 1D,
            sourceHeight: 1D,
            rotationDegrees: 0D,
            rotationCenterX: x + (width / 2D),
            rotationCenterY: y + (height / 2D),
            flipHorizontal: false,
            flipVertical: false);
    }

    /// <summary>
    /// Draws an image using a shared projection that carries placement, source crop, rotation, and flips.
    /// </summary>
    /// <param name="image">Image to draw.</param>
    /// <param name="projection">Shared image projection.</param>
    public void DrawImage(OfficeRasterImage image, OfficeImageProjection projection) {
        DrawImage(image, projection, interpolate: true);
    }

    /// <summary>Draws an image using a shared projection and the requested sampling behavior.</summary>
    public void DrawImage(OfficeRasterImage image, OfficeImageProjection projection, bool interpolate) {
        DrawImage(
            image,
            projection.X,
            projection.Y,
            projection.Width,
            projection.Height,
            projection.SourceLeft,
            projection.SourceTop,
            projection.SourceWidth,
            projection.SourceHeight,
            projection.RotationDegrees,
            projection.RotationCenterX,
            projection.RotationCenterY,
            projection.FlipHorizontal,
            projection.FlipVertical,
            interpolate);
    }

    /// <summary>
    /// Draws a source rectangle from an image scaled into the supplied destination rectangle.
    /// Source coordinates are normalized, where 0 is the left/top edge and 1 is the right/bottom edge.
    /// </summary>
    public void DrawImage(OfficeRasterImage image, double x, double y, double width, double height, double sourceLeft, double sourceTop, double sourceWidth, double sourceHeight) {
        DrawImage(
            image,
            x,
            y,
            width,
            height,
            sourceLeft,
            sourceTop,
            sourceWidth,
            sourceHeight,
            rotationDegrees: 0D,
            rotationCenterX: x + (width / 2D),
            rotationCenterY: y + (height / 2D),
            flipHorizontal: false,
            flipVertical: false);
    }

    /// <summary>Draws an image scaled and rotated around the supplied rotation center.</summary>
    public void DrawImage(OfficeRasterImage image, double x, double y, double width, double height, double rotationDegrees, double rotationCenterX, double rotationCenterY) {
        DrawImage(
            image,
            x,
            y,
            width,
            height,
            sourceLeft: 0D,
            sourceTop: 0D,
            sourceWidth: 1D,
            sourceHeight: 1D,
            rotationDegrees,
            rotationCenterX,
            rotationCenterY,
            flipHorizontal: false,
            flipVertical: false);
    }

    /// <summary>
    /// Draws a source rectangle from an image into the supplied destination rectangle with optional rotation and flips.
    /// Source coordinates are normalized, where 0 is the left/top edge and 1 is the right/bottom edge.
    /// </summary>
    public void DrawImage(
        OfficeRasterImage image,
        double x,
        double y,
        double width,
        double height,
        double sourceLeft,
        double sourceTop,
        double sourceWidth,
        double sourceHeight,
        double rotationDegrees,
        double rotationCenterX,
        double rotationCenterY,
        bool flipHorizontal,
        bool flipVertical) {
        DrawImage(image, x, y, width, height, sourceLeft, sourceTop, sourceWidth, sourceHeight,
            rotationDegrees, rotationCenterX, rotationCenterY, flipHorizontal, flipVertical, interpolate: true);
    }

    /// <summary>Draws a transformed image with explicit scaling interpolation behavior.</summary>
    /// <remarks>Interpolated drawing antialiases the image boundary using pixel area coverage. Nearest sampling selects pixels by their centres.</remarks>
    public void DrawImage(
        OfficeRasterImage image,
        double x,
        double y,
        double width,
        double height,
        double sourceLeft,
        double sourceTop,
        double sourceWidth,
        double sourceHeight,
        double rotationDegrees,
        double rotationCenterX,
        double rotationCenterY,
        bool flipHorizontal,
        bool flipVertical,
        bool interpolate) {
        if (image == null || width <= 0D || height <= 0D) {
            return;
        }

        sourceLeft = Clamp(sourceLeft, 0D, 1D);
        sourceTop = Clamp(sourceTop, 0D, 1D);
        sourceWidth = Math.Min(Math.Max(0D, sourceWidth), 1D - sourceLeft);
        sourceHeight = Math.Min(Math.Max(0D, sourceHeight), 1D - sourceTop);
        if (sourceWidth <= 0D || sourceHeight <= 0D) {
            return;
        }

        var projection = new OfficeImageProjection(
            new OfficeImagePlacement(x, y, width, height),
            new OfficeImageSourceCrop(
                sourceLeft,
                sourceTop,
                Math.Max(0D, 1D - sourceLeft - sourceWidth),
                Math.Max(0D, 1D - sourceTop - sourceHeight)),
            rotationDegrees,
            rotationCenterX,
            rotationCenterY,
            flipHorizontal,
            flipVertical);
        DrawImageThroughTransform(image, ScaleCoordinates(projection.CreateUnitSquareTransform()),
            sourceLeft, sourceTop, sourceWidth, sourceHeight, interpolate);
    }

    /// <summary>Draws a whole image through a drawing-space transform of its unit square, such as a sheared PDF image matrix.</summary>
    internal void DrawImage(OfficeRasterImage image, OfficeTransform unitSquare, bool interpolate) {
        if (image == null) return;
        DrawImageThroughTransform(image, ScaleCoordinates(unitSquare), 0D, 0D, 1D, 1D, interpolate);
    }

    // Every destination pixel maps back through the inverse transform, so any affine paints its exact parallelogram.
    private void DrawImageThroughTransform(OfficeRasterImage image, OfficeTransform imageTransform,
        double sourceLeft, double sourceTop, double sourceWidth, double sourceHeight, bool interpolate) {
        if (!imageTransform.TryInvert(out OfficeTransform inverseTransform)) {
            return;
        }

        if (PdfImageSampling) {
            DrawPdfImage(image, imageTransform, inverseTransform, sourceLeft, sourceTop, sourceWidth, sourceHeight, interpolate);
            return;
        }
        (double minX, double minY, double maxX, double maxY) = imageTransform.TransformRectangleBounds(0D, 0D, 1D, 1D);
        if (!IntersectsVisibleImageBounds((minX, minY, maxX, maxY), interpolate)) return;
        image = PrepareImageSource(image);
        if (interpolate) image = PrefilterImage(image,
            SamplingAxisLength(inverseTransform.M11, inverseTransform.M21) * image.Width * sourceWidth,
            SamplingAxisLength(inverseTransform.M12, inverseTransform.M22) * image.Height * sourceHeight);

        int left = Clamp((int)Math.Floor(minX), 0, Width - 1);
        int top = Clamp((int)Math.Floor(minY), 0, Height - 1);
        int right = Clamp((int)Math.Ceiling(maxX), 0, Width - 1);
        int bottom = Clamp((int)Math.Ceiling(maxY), 0, Height - 1);
        ImageBoundaryCoverage? boundary = interpolate ? new ImageBoundaryCoverage(inverseTransform, 1D, 1D) : null;
        _cancellationToken.ThrowIfCancellationRequested();
        _transformedTextBudget.ChargePaintPixels((long)(right - left + 1) * (bottom - top + 1));
        for (int py = top; py <= bottom; py++) {
            _cancellationToken.ThrowIfCancellationRequested();
            for (int px = left; px <= right; px++) {
                OfficePoint unit = inverseTransform.TransformPoint(new OfficePoint(px + 0.5D, py + 0.5D));
                double coverage = boundary?.GetCoverage(unit, out unit) ?? 1D;
                if (coverage <= 0D) continue;
                double u = unit.X;
                double v = unit.Y;
                if (!interpolate && (u < 0D || u >= 1D || v < 0D || v >= 1D)) {
                    continue;
                }

                double sourceX = ((sourceLeft + (u * sourceWidth)) * image.Width) - 0.5D;
                double sourceY = ((sourceTop + (v * sourceHeight)) * image.Height) - 0.5D;

                OfficeColor color = interpolate
                    ? SampleBilinear(image, sourceX, sourceY)
                    : image.GetPixel(
                        Clamp((int)Math.Floor(sourceX + 0.5D), 0, image.Width - 1),
                        Clamp((int)Math.Floor(sourceY + 0.5D), 0, image.Height - 1));
                BlendPixel(px, py, ApplyCoverage(color, coverage));
            }
        }
        _cancellationToken.ThrowIfCancellationRequested();
    }

    /// <summary>Draws an image through an arbitrary destination-space affine transform, snapshotting a canvas-image source.</summary>
    /// <remarks>Image boundaries use pixel area coverage; interior colors are sampled with premultiplied alpha.</remarks>
    public void DrawAffineImage(OfficeRasterImage image, OfficeTransform transform, double opacity = 1D) =>
        DrawAffineImage(image, transform, opacity, interpolate: true);

    internal void DrawAffineImage(OfficeRasterImage image, OfficeTransform transform, double opacity, bool interpolate, bool antialiasBoundary = true) {
        transform = ScaleCoordinates(transform);
        ArgumentNullException.ThrowIfNull(image);
        if (double.IsNaN(opacity) || double.IsInfinity(opacity) || opacity < 0D || opacity > 1D) {
            throw new ArgumentOutOfRangeException(nameof(opacity), "Image opacity must be between zero and one.");
        }
        if (opacity <= 0D || !transform.TryInvert(out OfficeTransform inverse)) return;

        (double minX, double minY, double maxX, double maxY) = transform.TransformRectangleBounds(0D, 0D, image.Width, image.Height);
        bool useAreaCoverage = interpolate && antialiasBoundary;
        if (!IntersectsVisibleImageBounds((minX, minY, maxX, maxY), useAreaCoverage)) return;
        image = PrepareImageSource(image);
        if (interpolate) image = PrefilterAffineImage(image, ref inverse);
        ImageBoundaryCoverage? boundary = useAreaCoverage ? new ImageBoundaryCoverage(inverse, image.Width, image.Height) : null;
        int left = Clamp((int)Math.Floor(minX), 0, Width - 1);
        int top = Clamp((int)Math.Floor(minY), 0, Height - 1);
        int right = Clamp((int)Math.Ceiling(maxX), 0, Width - 1);
        int bottom = Clamp((int)Math.Ceiling(maxY), 0, Height - 1);
        _transformedTextBudget.ChargePaintPixels((long)(right - left + 1) * (bottom - top + 1));
        bool copiesPixels = IsWholePixelMove(inverse);
        for (int py = top; py <= bottom; py++) {
            _cancellationToken.ThrowIfCancellationRequested();
            if (copiesPixels) {
                double sourceRow = py + inverse.OffsetY;
                if (sourceRow < 0D || sourceRow >= image.Height) continue;
                CopyPixelRow(image, (int)sourceRow, inverse.OffsetX, left, right, py, opacity, OfficeBlendMode.Normal);
                continue;
            }
            for (int px = left; px <= right; px++) {
                OfficePoint source = inverse.TransformPoint(new OfficePoint(px + 0.5D, py + 0.5D));
                double coverage = boundary?.GetCoverage(source, out source) ?? 1D;
                if (coverage <= 0D || (boundary == null &&
                    (source.X < 0D || source.X >= image.Width || source.Y < 0D || source.Y >= image.Height))) continue;
                OfficeColor color = interpolate
                    ? SampleBilinear(image, source.X - 0.5D, source.Y - 0.5D)
                    : image.GetPixel(
                        Clamp((int)Math.Floor(source.X), 0, image.Width - 1),
                        Clamp((int)Math.Floor(source.Y), 0, image.Height - 1));
                color = ApplyCoverage(color, coverage * opacity);
                BlendPixel(px, py, color);
            }
        }
    }

    private static double IsLeft(OfficePoint start, OfficePoint end, double x, double y) =>
        ((end.X - start.X) * (y - start.Y)) - ((x - start.X) * (end.Y - start.Y));

    private void BlendPixel(int x, int y, OfficeColor color) {
        _cancellationToken.ThrowIfCancellationRequested();
        double clip = GetClipCoverage(x, y);
        if (clip <= 0D) {
            return;
        }
        if (clip < 1D) color = ApplyCoverage(color, clip);

        if (_image != null) {
            _image.BlendPixel(x, y, color);
            return;
        }

        _target!.BlendPixel(x, y, color);
    }

    private bool IsOutsideCanvas(double x, double y, double width, double height) =>
        x >= Width || y >= Height || x + width <= 0D || y + height <= 0D;

    // Whole-pixel moves put every destination pixel on exactly one source pixel, so there is nothing to sample.
    private static bool IsWholePixelMove(OfficeTransform inverse) =>
        inverse.M11 == 1D && inverse.M22 == 1D && inverse.M12 == 0D && inverse.M21 == 0D
            && inverse.OffsetX == Math.Floor(inverse.OffsetX) && inverse.OffsetY == Math.Floor(inverse.OffsetY);

    /// <summary>Paints the visible pixels of one source row that lands on whole destination pixels.</summary>
    /// <remarks>Layers are mostly clear, so runs without colour are skipped before any pixel is composited.</remarks>
    private void CopyPixelRow(OfficeRasterImage image, int sourceRow, double sourceOffset, int left, int right, int y, double opacity,
        OfficeBlendMode blendMode) {
        int first = (int)Math.Max(left, -sourceOffset);
        int last = (int)Math.Min(right, image.Width - 1D - sourceOffset);
        if (first > last) return;
        ReadOnlySpan<uint> source = System.Runtime.InteropServices.MemoryMarshal.Cast<byte, uint>(
            image.PixelBuffer.AsSpan(((sourceRow * image.Width) + (int)(first + sourceOffset)) * 4, (last - first + 1) * 4));
        int openFirst = first, openLast = last;
        if (blendMode == OfficeBlendMode.Normal && _image != null &&
            (_clipRegion == null || _clipRegion.TryGetUnclippedColumns(y, ref openFirst, ref openLast))) {
            CompositeOpenPixels(source.Slice(openFirst - first, openLast - openFirst + 1), _image, openFirst, y, opacity);
            if (openFirst == first && openLast == last) return;
        } else {
            openFirst = last + 1;
            openLast = last;
        }
        for (int index = 0; index < source.Length; index++) {
#if NET8_0_OR_GREATER
            int skipped = source.Slice(index).IndexOfAnyExcept(0U);
            if (skipped < 0) return;
            index += skipped;
#else
            if (source[index] == 0U) continue;
#endif
            if (first + index >= openFirst && first + index <= openLast) {
                index = openLast - first;
                continue;
            }
            OfficeColor pixel = image.GetPixel((int)(first + sourceOffset) + index, sourceRow);
            if (pixel.A == 0) continue;
            if (blendMode == OfficeBlendMode.Normal) {
                BlendPixel(first + index, y, ApplyCoverage(pixel, opacity));
            } else {
                double clip = GetClipCoverage(first + index, y);
                if (clip > 0D) CompositeBlendPixel(first + index, y, ApplyCoverage(pixel, opacity * clip), blendMode);
            }
        }
    }

    // Composites source-over pixels that no clip touches, giving what BlendPixel gives for each of them: opaque pixels
    // replace the target, and equal neighbours over equal targets, as in a flat tint, blend once.
    private void CompositeOpenPixels(ReadOnlySpan<uint> source, OfficeRasterImage image, int x, int y, double opacity) {
        _cancellationToken.ThrowIfCancellationRequested();
        Span<uint> target = System.Runtime.InteropServices.MemoryMarshal.Cast<byte, uint>(
            image.PixelBuffer.AsSpan(((y * image.Width) + x) * 4, source.Length * 4));
        ReadOnlySpan<byte> channels = System.Runtime.InteropServices.MemoryMarshal.Cast<uint, byte>(source);
        bool unchanged = opacity >= 0.999D;
        uint lastSource = 0U, lastTarget = 0U, lastResult = 0U;
        for (int index = 0; index < source.Length; index++) {
            uint pixel = source[index];
            if (pixel == 0U) {
#if NET8_0_OR_GREATER
                int skipped = source.Slice(index).IndexOfAnyExcept(0U);
                if (skipped < 0) return;
                index += skipped - 1;
#endif
                continue;
            }
            byte alpha = channels[index * 4 + 3];
            if (alpha == 0) continue;
            if (unchanged && alpha == 255) {
                int end = index + 1;
                while (end < source.Length && channels[end * 4 + 3] == 255) end++;
                source.Slice(index, end - index).CopyTo(target.Slice(index));
                index = end - 1;
                continue;
            }
            uint backdrop = target[index];
            if (pixel == lastSource && backdrop == lastTarget) {
                target[index] = lastResult;
                continue;
            }
            image.BlendPixel(x + index, y, ApplyCoverage(OfficeColor.FromRgba(channels[index * 4], channels[index * 4 + 1], channels[index * 4 + 2], alpha), opacity));
            lastSource = pixel; lastTarget = backdrop; lastResult = target[index];
        }
    }

    private static OfficeColor SampleBilinear(OfficeRasterImage image, double sourceX, double sourceY) {
        int x0 = Clamp((int)Math.Floor(sourceX), 0, image.Width - 1);
        int y0 = Clamp((int)Math.Floor(sourceY), 0, image.Height - 1);
        int x1 = Clamp(x0 + 1, 0, image.Width - 1);
        int y1 = Clamp(y0 + 1, 0, image.Height - 1);
        double tx = Clamp(sourceX - x0, 0D, 1D);
        double ty = Clamp(sourceY - y0, 0D, 1D);
        return InterpolateTexels(image.PixelBuffer, y0 * image.Width, y1 * image.Width, x0, x1, tx, ty);
    }

    /// <summary>Interpolates four neighbouring texels, given as pixel offsets of their rows and columns.</summary>
    private static OfficeColor InterpolateTexels(byte[] pixels, int row0, int row1, int x0, int x1, double tx, double ty) {
        ReadOnlySpan<uint> texels = System.Runtime.InteropServices.MemoryMarshal.Cast<byte, uint>(pixels);
        uint packed = texels[row0 + x0];
        OfficeColor c00 = ReadTexel(pixels, row0 + x0);
        // Flat areas are common, and equal texels interpolate to themselves.
        if (packed == texels[row0 + x1] && packed == texels[row1 + x0] && packed == texels[row1 + x1]) {
            return c00.A == 0 ? OfficeColor.Transparent : c00;
        }
        OfficeColor c10 = ReadTexel(pixels, row0 + x1);
        OfficeColor c01 = ReadTexel(pixels, row1 + x0);
        OfficeColor c11 = ReadTexel(pixels, row1 + x1);
        double w00 = (1D - tx) * (1D - ty);
        double w10 = tx * (1D - ty);
        double w01 = (1D - tx) * ty;
        double w11 = tx * ty;
        double alpha = (c00.A * w00) + (c10.A * w10) + (c01.A * w01) + (c11.A * w11);
        if (alpha <= 0D) {
            return OfficeColor.Transparent;
        }

        return OfficeColor.FromRgba(
            SamplePremultipliedChannel(c00.R, c00.A, w00, c10.R, c10.A, w10, c01.R, c01.A, w01, c11.R, c11.A, w11, alpha),
            SamplePremultipliedChannel(c00.G, c00.A, w00, c10.G, c10.A, w10, c01.G, c01.A, w01, c11.G, c11.A, w11, alpha),
            SamplePremultipliedChannel(c00.B, c00.A, w00, c10.B, c10.A, w10, c01.B, c01.A, w01, c11.B, c11.A, w11, alpha),
            (byte)Math.Round(Clamp(alpha, 0D, 255D)));
    }

    private static OfficeColor ReadTexel(byte[] pixels, int index) {
        int offset = index * 4;
        return OfficeColor.FromRgba(pixels[offset], pixels[offset + 1], pixels[offset + 2], pixels[offset + 3]);
    }

    private static byte SamplePremultipliedChannel(
        byte c00,
        byte a00,
        double w00,
        byte c10,
        byte a10,
        double w10,
        byte c01,
        byte a01,
        double w01,
        byte c11,
        byte a11,
        double w11,
        double alpha) {
        double premultiplied =
            (c00 * a00 * w00) +
            (c10 * a10 * w10) +
            (c01 * a01 * w01) +
            (c11 * a11 * w11);
        return (byte)Math.Round(Clamp(premultiplied / alpha, 0D, 255D));
    }

    private static double Distance(double x1, double y1, double x2, double y2) {
        double dx = x2 - x1;
        double dy = y2 - y1;
        return Math.Sqrt((dx * dx) + (dy * dy));
    }

    private static OfficePoint CreateArcStartPoint(double centerX, double centerY, double radiusX, double radiusY, double startRadians, double rotationRadians, double rotationCenterX, double rotationCenterY) {
        OfficePoint point = new OfficePoint(centerX + (Math.Cos(startRadians) * radiusX), centerY + (Math.Sin(startRadians) * radiusY));
        return Math.Abs(rotationRadians) > 0.000001D
            ? OfficeGeometry.RotatePoint(point, rotationCenterX, rotationCenterY, rotationRadians)
            : point;
    }

    private static OfficeColor ApplyCoverage(OfficeColor color, double coverage) {
        if (coverage >= 0.999D) {
            return color;
        }

        byte alpha = (byte)Math.Round(color.A * Clamp(coverage, 0D, 1D));
        return OfficeColor.FromRgba(color.R, color.G, color.B, alpha);
    }

    private static OfficeColor Interpolate(OfficeColor start, OfficeColor end, double ratio) {
        double inverse = 1D - ratio;
        double alpha = (start.A * inverse) + (end.A * ratio);
        if (alpha <= double.Epsilon) return OfficeColor.Transparent;
        byte r = ToByte(((start.R * start.A * inverse) + (end.R * end.A * ratio)) / alpha);
        byte g = ToByte(((start.G * start.A * inverse) + (end.G * end.A * ratio)) / alpha);
        byte b = ToByte(((start.B * start.A * inverse) + (end.B * end.A * ratio)) / alpha);
        byte a = ToByte(alpha);
        return OfficeColor.FromRgba(r, g, b, a);
    }

    private static byte ToByte(double value) =>
        (byte)Math.Max(0, Math.Min(255, (int)Math.Round(value)));

    private static OfficeColor InterpolateGradient(OfficeLinearGradient gradient, double ratio) {
        return InterpolateGradientStops(gradient.Stops, ratio, gradient.InterpolateAlphaSeparately, gradient.ColorInterpolation);
    }

    private static OfficeColor InterpolateGradient(OfficeRadialGradient gradient, double ratio) {
        return double.IsNaN(ratio) ? gradient.OutsideColor ?? OfficeColor.Transparent
            : InterpolateGradientStops(gradient.Stops, ratio, gradient.InterpolateAlphaSeparately, gradient.ColorInterpolation);
    }

    internal static OfficeColor InterpolateGradientStops(IReadOnlyList<OfficeGradientStop> stops, double ratio, bool separateAlpha = false, OfficeGradientColorInterpolation interpolation = OfficeGradientColorInterpolation.Srgb) {
        if (ratio <= stops[0].Offset) {
            return stops[0].Color;
        }

        // Stops are in offset order; the segment ends at the first one that the ratio does not pass.
        int low = 1, high = stops.Count;
        while (low < high) {
            int middle = (low + high) >> 1;
            if (ratio <= stops[middle].Offset) high = middle;
            else low = middle + 1;
        }
        if (low == stops.Count) return stops[stops.Count - 1].Color;

        OfficeGradientStop next = stops[low], previous = stops[low - 1];
        double span = next.Offset - previous.Offset;
        double localRatio = span <= double.Epsilon ? 0D : (ratio - previous.Offset) / span;
        localRatio = Clamp(localRatio, 0D, 1D);
        // Imported SVG/XPS retains separate alpha interpolation; canvas
        // gradients interpolate premultiplied channels in either color space.
        if (interpolation == OfficeGradientColorInterpolation.LinearRgb) return OfficeGradientColors.Interpolate(previous.Color, next.Color, localRatio, interpolation, separateAlpha);
        if (separateAlpha) return OfficeColor.FromRgba(
            InterpolateByte(previous.Color.R, next.Color.R, localRatio),
            InterpolateByte(previous.Color.G, next.Color.G, localRatio),
            InterpolateByte(previous.Color.B, next.Color.B, localRatio),
            InterpolateByte(previous.Color.A, next.Color.A, localRatio));
        return Interpolate(previous.Color, next.Color, localRatio);
    }

    internal static double ComputeRadialRatio(OfficeRadialGradient gradient, double x, double y) => gradient.SampleRatio(x, y);

    private static byte InterpolateByte(byte start, byte end, double ratio) =>
        (byte)Math.Max(0, Math.Min(255, (int)Math.Round(start + ((end - start) * ratio))));

    private static int Clamp(int value, int min, int max) => value < min ? min : value > max ? max : value;

    private static double Clamp(double value, double min, double max) => value < min ? min : value > max ? max : value;
}
