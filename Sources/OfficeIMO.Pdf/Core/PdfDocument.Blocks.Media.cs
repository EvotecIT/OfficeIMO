#pragma warning disable RS0026 // The short alt-text image overload keeps the common meaningful-image call positional.
using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

public sealed partial class PdfDocument {
    /// <summary>Adds foreground page content at absolute top-left page coordinates.</summary>
    internal PdfDocument Canvas(System.Action<PdfPageCanvas> build) {
        Guard.NotNull(build, nameof(build));
        var canvas = new PdfPageCanvas();
        build(canvas);
        AddBlock(new PdfCanvasBlock(canvas.Items));
        return this;
    }

    /// <summary>
    /// Adds page content that <paramref name="build"/> composes only when the page is laid out. The content can be read more
    /// than once, so it has to come out the same every time.
    /// </summary>
    internal PdfDocument DeferredCanvas(System.Action<PdfPageCanvas> build) {
        Guard.NotNull(build, nameof(build));
        AddBlock(new PdfCanvasBlock(() => {
            var canvas = new PdfPageCanvas();
            build(canvas);
            return canvas.Items;
        }) { AwaitsTextCheck = true });
        return this;
    }

    /// <summary>
    /// Adds page content that is composed and checked now, for a document that is written once and dropped. Plain content
    /// without findings is composed again when the page is laid out, so a long document does not hold the content of all its pages.
    /// </summary>
    /// <param name="build">Composes the content, with the same result on every call.</param>
    /// <param name="isRepeatable">Read after the first call: whether another call adds nothing but the content.</param>
    /// <param name="releaseSource">Releases what the content is composed from, once the page is laid out.</param>
    /// <param name="cancellationToken">Token checked while the text is checked.</param>
    internal PdfDocument RepeatableCanvas(System.Action<PdfPageCanvas> build, System.Func<bool> isRepeatable, System.Action releaseSource, System.Threading.CancellationToken cancellationToken) {
        Guard.NotNull(build, nameof(build));
        Guard.NotNull(isRepeatable, nameof(isRepeatable));
        IReadOnlyList<PdfCanvasItem> Compose() {
            var canvas = new PdfPageCanvas();
            build(canvas);
            return canvas.Items;
        }
        IReadOnlyList<PdfCanvasItem> items = Compose();
        AddBlock(isRepeatable() && IsPlainContent(items) && !HasTextFindings(items, CompositionOptions, cancellationToken)
            ? new PdfCanvasBlock(Compose) { HasCheckedText = true, ReleaseSource = releaseSource }
            : new PdfCanvasBlock(items) { ReleaseSource = releaseSource });
        return this;
    }

    // Pictures, form fields and placed glyphs hold resources that are prepared once, so such pages keep their content.
    private static bool IsPlainContent(IReadOnlyList<PdfCanvasItem> items) => items.All(static item => item switch {
        PdfCanvasTextItem or PdfCanvasDrawingItem or PdfCanvasOutlineItem or PdfCanvasNamedDestinationItem or PdfCanvasNamedDestinationLinkItem => true,
        PdfCanvasStructureItem structure => IsPlainContent(structure.Items),
        PdfCanvasArtifactItem artifact => IsPlainContent(artifact.Items),
        PdfCanvasClipItem clip => IsPlainContent(clip.Items),
        PdfCanvasEffectItem effect => IsPlainContent(effect.Items),
        _ => false
    });

    /// <summary>Adds a shared OfficeIMO.Drawing shape at the current flow position.</summary>
    internal PdfDocument Shape(OfficeShape shape, OfficeAlignment? alignment = null, double? spacingBefore = null, double? spacingAfter = null, PdfDrawingStyle? style = null, string? linkUri = null, string? linkContents = null) {
        AddBlock(CreateShapeBlock(shape, alignment, spacingBefore, spacingAfter, style, linkUri, linkContents));
        return this;
    }

    /// <summary>Adds a shared OfficeIMO.Drawing scene at the current flow position.</summary>
    internal PdfDocument Drawing(OfficeDrawing drawing, OfficeAlignment? alignment = null, double? spacingBefore = null, double? spacingAfter = null, PdfDrawingStyle? style = null, string? linkUri = null, string? linkContents = null) {
        AddBlock(CreateDrawingBlock(drawing, alignment, spacingBefore, spacingAfter, style, linkUri, linkContents));
        return this;
    }

    /// <summary>Adds a flow line using the shared OfficeIMO.Drawing shape descriptor.</summary>
    internal PdfDocument Line(double x1, double y1, double x2, double y2, global::OfficeIMO.OfficeColor? strokeColor = null, double strokeWidth = 1, OfficeAlignment? alignment = null, double? spacingBefore = null, double? spacingAfter = null, OfficeStrokeDashStyle strokeDashStyle = OfficeStrokeDashStyle.Solid, OfficeStrokeLineCap? strokeLineCap = null, OfficeStrokeLineJoin? strokeLineJoin = null, PdfDrawingStyle? style = null, string? linkUri = null, string? linkContents = null) {
        var shape = OfficeShape.Line(x1, y1, x2, y2);
        shape.StrokeColor = (strokeColor ?? global::OfficeIMO.OfficeColor.FromNormalizedRgb(0.5D, 0.5D, 0.5D));
        shape.StrokeWidth = strokeWidth;
        shape.StrokeDashStyle = strokeDashStyle;
        shape.StrokeLineCap = strokeLineCap;
        shape.StrokeLineJoin = strokeLineJoin;
        return Shape(shape, alignment, spacingBefore, spacingAfter, style, linkUri, linkContents);
    }

    /// <summary>Adds a flow rectangle using the shared OfficeIMO.Drawing shape descriptor.</summary>
    internal PdfDocument Rectangle(double width, double height, global::OfficeIMO.OfficeColor? strokeColor = null, double strokeWidth = 1, global::OfficeIMO.OfficeColor? fillColor = null, OfficeAlignment? alignment = null, double? spacingBefore = null, double? spacingAfter = null, OfficeStrokeDashStyle strokeDashStyle = OfficeStrokeDashStyle.Solid, OfficeStrokeLineCap? strokeLineCap = null, OfficeStrokeLineJoin? strokeLineJoin = null, PdfDrawingStyle? style = null, string? linkUri = null, string? linkContents = null) {
        var shape = OfficeShape.Rectangle(width, height);
        shape.StrokeColor = (strokeColor ?? global::OfficeIMO.OfficeColor.FromNormalizedRgb(0.5D, 0.5D, 0.5D));
        shape.StrokeWidth = strokeWidth;
        shape.StrokeDashStyle = strokeDashStyle;
        shape.StrokeLineCap = strokeLineCap;
        shape.StrokeLineJoin = strokeLineJoin;
        shape.FillColor = fillColor;
        return Shape(shape, alignment, spacingBefore, spacingAfter, style, linkUri, linkContents);
    }

    /// <summary>Adds a flow rounded rectangle using the shared OfficeIMO.Drawing shape descriptor.</summary>
    internal PdfDocument RoundedRectangle(double width, double height, double cornerRadius, global::OfficeIMO.OfficeColor? strokeColor = null, double strokeWidth = 1, global::OfficeIMO.OfficeColor? fillColor = null, OfficeAlignment? alignment = null, double? spacingBefore = null, double? spacingAfter = null, OfficeStrokeDashStyle strokeDashStyle = OfficeStrokeDashStyle.Solid, OfficeStrokeLineCap? strokeLineCap = null, OfficeStrokeLineJoin? strokeLineJoin = null, PdfDrawingStyle? style = null, string? linkUri = null, string? linkContents = null) {
        var shape = OfficeShape.RoundedRectangle(width, height, cornerRadius);
        shape.StrokeColor = (strokeColor ?? global::OfficeIMO.OfficeColor.FromNormalizedRgb(0.5D, 0.5D, 0.5D));
        shape.StrokeWidth = strokeWidth;
        shape.StrokeDashStyle = strokeDashStyle;
        shape.StrokeLineCap = strokeLineCap;
        shape.StrokeLineJoin = strokeLineJoin;
        shape.FillColor = fillColor;
        return Shape(shape, alignment, spacingBefore, spacingAfter, style, linkUri, linkContents);
    }

    /// <summary>Adds a flow ellipse using the shared OfficeIMO.Drawing shape descriptor.</summary>
    internal PdfDocument Ellipse(double width, double height, global::OfficeIMO.OfficeColor? strokeColor = null, double strokeWidth = 1, global::OfficeIMO.OfficeColor? fillColor = null, OfficeAlignment? alignment = null, double? spacingBefore = null, double? spacingAfter = null, OfficeStrokeDashStyle strokeDashStyle = OfficeStrokeDashStyle.Solid, OfficeStrokeLineCap? strokeLineCap = null, OfficeStrokeLineJoin? strokeLineJoin = null, PdfDrawingStyle? style = null, string? linkUri = null, string? linkContents = null) {
        var shape = OfficeShape.Ellipse(width, height);
        shape.StrokeColor = (strokeColor ?? global::OfficeIMO.OfficeColor.FromNormalizedRgb(0.5D, 0.5D, 0.5D));
        shape.StrokeWidth = strokeWidth;
        shape.StrokeDashStyle = strokeDashStyle;
        shape.StrokeLineCap = strokeLineCap;
        shape.StrokeLineJoin = strokeLineJoin;
        shape.FillColor = fillColor;
        return Shape(shape, alignment, spacingBefore, spacingAfter, style, linkUri, linkContents);
    }

    /// <summary>Adds a flow polygon using the shared OfficeIMO.Drawing shape descriptor.</summary>
    internal PdfDocument Polygon(System.Collections.Generic.IEnumerable<OfficePoint> points, global::OfficeIMO.OfficeColor? strokeColor = null, double strokeWidth = 1, global::OfficeIMO.OfficeColor? fillColor = null, OfficeAlignment? alignment = null, double? spacingBefore = null, double? spacingAfter = null, OfficeStrokeDashStyle strokeDashStyle = OfficeStrokeDashStyle.Solid, OfficeStrokeLineCap? strokeLineCap = null, OfficeStrokeLineJoin? strokeLineJoin = null, PdfDrawingStyle? style = null, string? linkUri = null, string? linkContents = null) {
        var shape = OfficeShape.Polygon(points);
        shape.StrokeColor = (strokeColor ?? global::OfficeIMO.OfficeColor.FromNormalizedRgb(0.5D, 0.5D, 0.5D));
        shape.StrokeWidth = strokeWidth;
        shape.StrokeDashStyle = strokeDashStyle;
        shape.StrokeLineCap = strokeLineCap;
        shape.StrokeLineJoin = strokeLineJoin;
        shape.FillColor = fillColor;
        return Shape(shape, alignment, spacingBefore, spacingAfter, style, linkUri, linkContents);
    }

    /// <summary>Adds a flow path using the shared OfficeIMO.Drawing shape descriptor.</summary>
    internal PdfDocument Path(System.Collections.Generic.IEnumerable<OfficePathCommand> commands, global::OfficeIMO.OfficeColor? strokeColor = null, double strokeWidth = 1, global::OfficeIMO.OfficeColor? fillColor = null, OfficeAlignment? alignment = null, double? spacingBefore = null, double? spacingAfter = null, OfficeStrokeDashStyle strokeDashStyle = OfficeStrokeDashStyle.Solid, OfficeStrokeLineCap? strokeLineCap = null, OfficeStrokeLineJoin? strokeLineJoin = null, PdfDrawingStyle? style = null, string? linkUri = null, string? linkContents = null) {
        var shape = OfficeShape.Path(commands);
        shape.StrokeColor = (strokeColor ?? global::OfficeIMO.OfficeColor.FromNormalizedRgb(0.5D, 0.5D, 0.5D));
        shape.StrokeWidth = strokeWidth;
        shape.StrokeDashStyle = strokeDashStyle;
        shape.StrokeLineCap = strokeLineCap;
        shape.StrokeLineJoin = strokeLineJoin;
        shape.FillColor = fillColor;
        return Shape(shape, alignment, spacingBefore, spacingAfter, style, linkUri, linkContents);
    }

    /// <summary>Appends a raster image supported by OfficeIMO.Drawing at the current flow position.</summary>
    /// <param name="bytes">Supported image bytes.</param>
    /// <param name="width">Image frame width.</param>
    /// <param name="height">Image frame height.</param>
    /// <param name="style">Optional image style: alignment, fit, clipping, crop, spacing, rotation and alternative text. Omitted spacing comes from the current default image style.</param>
    /// <param name="linkUri">Optional absolute URI or catalog-base-relative URI for an image link annotation.</param>
    /// <param name="linkContents">Optional link annotation contents metadata.</param>
    public PdfImage AddImage(byte[] bytes, global::OfficeIMO.OfficeLength width, global::OfficeIMO.OfficeLength height, PdfImageStyle? style = null, string? linkUri = null, string? linkContents = null) =>
        AddImageCore(bytes, width.ToPoints(), height.ToPoints(), null, null, null, null, null, style, linkUri, linkContents, null);

    // Chaining forms used by adapters and tests that compose a document in one expression.
    internal PdfDocument Image(byte[] jpegBytes, double width, double height, OfficeAlignment? alignment = null, OfficeClipPath? clipPath = null, OfficeImageFit? fit = null, double? spacingBefore = null, double? spacingAfter = null, PdfImageStyle? style = null, string? linkUri = null, string? linkContents = null) {
        AddImageCore(jpegBytes, width, height, alignment, clipPath, fit, spacingBefore, spacingAfter, style, linkUri, linkContents, altText: null);
        return this;
    }

    internal PdfDocument Image(byte[] jpegBytes, double width, double height, string? altText) {
        AddImageCore(jpegBytes, width, height, null, null, null, null, null, null, null, null, altText);
        return this;
    }

    internal PdfDocument Image(byte[] jpegBytes, double width, double height, OfficeAlignment? alignment, OfficeClipPath? clipPath, OfficeImageFit? fit, double? spacingBefore, double? spacingAfter, PdfImageStyle? style, string? linkUri, string? linkContents, string? altText) {
        AddImageCore(jpegBytes, width, height, alignment, clipPath, fit, spacingBefore, spacingAfter, style, linkUri, linkContents, altText);
        return this;
    }

    private PdfImage AddImageCore(byte[] imageBytes, double width, double height, OfficeAlignment? alignment, OfficeClipPath? clipPath, OfficeImageFit? fit, double? spacingBefore, double? spacingAfter, PdfImageStyle? style, string? linkUri, string? linkContents, string? altText) {
        Guard.NotNullOrEmpty(imageBytes, nameof(imageBytes));
        Guard.Positive(width, nameof(width));
        Guard.Positive(height, nameof(height));
        Guard.OptionalUriAction(linkUri, nameof(linkUri));
        PdfImageStyle? imageStyle = CreateImageStyle(alignment, clipPath, fit, spacingBefore, spacingAfter, style, altText);
        if (imageStyle != null) {
            ValidateImageStyleForBox(imageStyle, width, height, nameof(clipPath));
        }

        PreparedImage prepared = PrepareImageKeepingSvg(imageBytes, keepDeepSamples: _options.FileVersion >= PdfFileVersion.Pdf15);
        if (imageStyle != null) {
            ValidateImageFitDimensions(prepared.Info, imageStyle.Fit, nameof(fit));
        }

        AddBlock(new ImageBlock(
            prepared.Data,
            width,
            height,
            prepared.Info,
            imageStyle,
            linkUri,
            linkContents,
            useDataSnapshot: true,
            preparedStream: prepared.PreparedStream,
            svgDrawing: prepared.SvgDrawing));
        return new PdfImage(global::OfficeIMO.OfficeLength.Points(width), global::OfficeIMO.OfficeLength.Points(height), imageStyle?.AltText);
    }

    internal static ShapeBlock CreateShapeBlock(OfficeShape shape, OfficeAlignment? alignment = null, double? spacingBefore = null, double? spacingAfter = null, PdfDrawingStyle? style = null, string? linkUri = null, string? linkContents = null) {
        ValidateShapeDescriptor(shape, linkUri);
        PdfDrawingStyle? drawingStyle = CreateDrawingStyle(alignment, spacingBefore, spacingAfter, style, "Shape");
        if (drawingStyle != null) {
            ValidateDrawingStyle(drawingStyle, "Shape");
        }

        return new ShapeBlock(shape, drawingStyle, linkUri, linkContents);
    }

    /// <summary>Validates the shared shape descriptor without creating a snapshot that the caller will discard.</summary>
    private static void ValidateShapeDescriptor(OfficeShape shape, string? linkUri = null, bool allowPathOverflow = false) {
        Guard.NotNull(shape, nameof(shape));
        if (shape.Kind == OfficeShapeKind.Line) {
            Guard.NonNegative(shape.Width, nameof(shape.Width));
            Guard.NonNegative(shape.Height, nameof(shape.Height));
        } else {
            Guard.Positive(shape.Width, nameof(shape.Width));
            Guard.Positive(shape.Height, nameof(shape.Height));
        }
        Guard.NonNegative(shape.StrokeWidth, nameof(shape.StrokeWidth));
        Guard.OptionalUriAction(linkUri, nameof(linkUri));
        ValidateOpacity(shape.FillOpacity, nameof(shape.FillOpacity));
        ValidateOpacity(shape.StrokeOpacity, nameof(shape.StrokeOpacity));
        ValidateShapeClipPath(shape);
        if (shape.Kind != OfficeShapeKind.Line && shape.Kind != OfficeShapeKind.Rectangle && shape.Kind != OfficeShapeKind.RoundedRectangle && shape.Kind != OfficeShapeKind.Ellipse && shape.Kind != OfficeShapeKind.Polygon && shape.Kind != OfficeShapeKind.Path) {
            throw new System.NotSupportedException($"OfficeIMO.Pdf currently supports {nameof(OfficeShapeKind.Line)}, {nameof(OfficeShapeKind.Rectangle)}, {nameof(OfficeShapeKind.RoundedRectangle)}, {nameof(OfficeShapeKind.Ellipse)}, {nameof(OfficeShapeKind.Polygon)}, and {nameof(OfficeShapeKind.Path)} shapes only.");
        }

        if (shape.Kind == OfficeShapeKind.Line) {
            if (shape.Points.Count != 2 || shape.Points[0] == shape.Points[1]) {
                throw new System.ArgumentException("Line shapes require exactly two different points.", nameof(shape));
            }

            for (int i = 0; i < shape.Points.Count; i++) {
                ValidatePointInsideShape(shape.Points[i], shape);
            }
        }

        if (shape.Kind == OfficeShapeKind.RoundedRectangle) {
            Guard.NonNegative(shape.CornerRadius, nameof(shape.CornerRadius));
            if (shape.CornerRadius > System.Math.Min(shape.Width, shape.Height) / 2D) {
                throw new System.ArgumentOutOfRangeException(nameof(shape), "Rounded rectangle corner radius cannot exceed half of the shape width or height.");
            }
        }

        if (shape.Kind == OfficeShapeKind.Polygon) {
            if (shape.Points.Count < 3) {
                throw new System.ArgumentException("Polygon shapes require at least three points.", nameof(shape));
            }

            for (int i = 0; i < shape.Points.Count; i++) {
                var point = shape.Points[i];
                Guard.NonNegative(point.X, nameof(shape.Points));
                Guard.NonNegative(point.Y, nameof(shape.Points));
                if (point.X > shape.Width || point.Y > shape.Height) {
                    throw new System.ArgumentOutOfRangeException(nameof(shape), "Polygon points must fit inside the shape width and height.");
                }
            }
        }

        if (shape.Kind == OfficeShapeKind.Path) {
            if (shape.PathCommands.Count == 0 || shape.PathCommands[0].Kind != OfficePathCommandKind.MoveTo) {
                throw new System.ArgumentException("Path shapes require commands starting with MoveTo.", nameof(shape));
            }

            for (int i = 0; i < shape.PathCommands.Count; i++) {
                var command = shape.PathCommands[i];
                switch (command.Kind) {
                    case OfficePathCommandKind.MoveTo:
                        ValidatePointInsideShape(command.Point, shape, allowPathOverflow);
                        break;
                    case OfficePathCommandKind.LineTo:
                        ValidatePointInsideShape(command.Point, shape, allowPathOverflow);
                        break;
                    case OfficePathCommandKind.QuadraticBezierTo:
                        ValidatePointInsideShape(command.ControlPoint1, shape, allowPathOverflow);
                        ValidatePointInsideShape(command.Point, shape, allowPathOverflow);
                        break;
                    case OfficePathCommandKind.CubicBezierTo:
                        ValidatePointInsideShape(command.ControlPoint1, shape, allowPathOverflow);
                        ValidatePointInsideShape(command.ControlPoint2, shape, allowPathOverflow);
                        ValidatePointInsideShape(command.Point, shape, allowPathOverflow);
                        break;
                    case OfficePathCommandKind.Close:
                        break;
                    default:
                        throw new System.ArgumentOutOfRangeException(nameof(shape), "Unsupported path command kind.");
                }
            }

        }

    }

    internal static PdfHorizontalRuleStyle? CreateHorizontalRuleStyle(double? thickness, global::OfficeIMO.OfficeColor? color, double? spacingBefore, double? spacingAfter, PdfHorizontalRuleStyle? style) {
        if (!thickness.HasValue && !color.HasValue && !spacingBefore.HasValue && !spacingAfter.HasValue && style == null) {
            return null;
        }

        var ruleStyle = style?.Clone() ?? new PdfHorizontalRuleStyle();
        if (thickness.HasValue) {
            ruleStyle.Thickness = global::OfficeIMO.OfficeLength.Points(thickness.Value);
        }

        if (color.HasValue) {
            ruleStyle.Color = color.Value;
        }

        if (spacingBefore.HasValue) {
            ruleStyle.SpacingBefore = global::OfficeIMO.OfficeLength.Points(spacingBefore.Value);
        }

        if (spacingAfter.HasValue) {
            ruleStyle.SpacingAfter = global::OfficeIMO.OfficeLength.Points(spacingAfter.Value);
        }

        return ruleStyle;
    }

    internal static PdfImageStyle? CreateImageStyle(OfficeAlignment? alignment, OfficeClipPath? clipPath, OfficeImageFit? fit, double? spacingBefore, double? spacingAfter, PdfImageStyle? style, string? altText = null) {
        if (!alignment.HasValue && clipPath == null && !fit.HasValue && !spacingBefore.HasValue && !spacingAfter.HasValue && style == null && altText == null) {
            return null;
        }

        var imageStyle = style?.Clone() ?? new PdfImageStyle();
        if (alignment.HasValue) {
            imageStyle.Alignment = alignment.Value;
        }

        if (clipPath != null) {
            imageStyle.ClipPath = clipPath;
        }

        if (fit.HasValue) {
            ValidateImageFit(fit.Value, nameof(fit));
            imageStyle.Fit = fit.Value;
        }

        if (spacingBefore.HasValue) {
            imageStyle.SpacingBefore = global::OfficeIMO.OfficeLength.Points(spacingBefore.Value);
        }

        if (spacingAfter.HasValue) {
            imageStyle.SpacingAfter = global::OfficeIMO.OfficeLength.Points(spacingAfter.Value);
        }

        if (altText != null) {
            imageStyle.AltText = altText;
        }

        return imageStyle;
    }

    internal static PdfDrawingStyle? CreateDrawingStyle(OfficeAlignment? alignment, double? spacingBefore, double? spacingAfter, PdfDrawingStyle? style, string objectName = "Drawing") {
        if (!alignment.HasValue && !spacingBefore.HasValue && !spacingAfter.HasValue && style == null) {
            return null;
        }

        var drawingStyle = style?.Clone() ?? new PdfDrawingStyle();
        if (alignment.HasValue) {
            Guard.LeftCenterRightAlign(alignment.Value, nameof(alignment), objectName);
            drawingStyle.Alignment = alignment.Value;
        }

        if (spacingBefore.HasValue) {
            if (spacingBefore.Value < 0 || double.IsNaN(spacingBefore.Value) || double.IsInfinity(spacingBefore.Value)) {
                throw new System.ArgumentException(objectName + " spacing before must be a non-negative finite value.", nameof(spacingBefore));
            }

            drawingStyle.SpacingBefore = global::OfficeIMO.OfficeLength.Points(spacingBefore.Value);
        }

        if (spacingAfter.HasValue) {
            if (spacingAfter.Value < 0 || double.IsNaN(spacingAfter.Value) || double.IsInfinity(spacingAfter.Value)) {
                throw new System.ArgumentException(objectName + " spacing after must be a non-negative finite value.", nameof(spacingAfter));
            }

            drawingStyle.SpacingAfter = global::OfficeIMO.OfficeLength.Points(spacingAfter.Value);
        }

        return drawingStyle;
    }

    internal static DrawingBlock CreateDrawingBlock(OfficeDrawing drawing, OfficeAlignment? alignment = null, double? spacingBefore = null, double? spacingAfter = null, PdfDrawingStyle? style = null, string? linkUri = null, string? linkContents = null, bool allowClippedOverflow = false) {
        return CreateDrawingBlock(drawing, alignment, spacingBefore, spacingAfter, style, linkUri, linkContents, allowClippedOverflow, useDrawingSnapshot: false);
    }

    /// <summary>Validates a scene before retaining its private immutable snapshot or creating a detached copy.</summary>
    internal static DrawingBlock CreateDrawingBlock(OfficeDrawing drawing, OfficeAlignment? alignment, double? spacingBefore, double? spacingAfter, PdfDrawingStyle? style, string? linkUri, string? linkContents, bool allowClippedOverflow, bool useDrawingSnapshot) {
        Guard.NotNull(drawing, nameof(drawing));
        Guard.Positive(drawing.Width, nameof(drawing.Width));
        Guard.Positive(drawing.Height, nameof(drawing.Height));
        Guard.OptionalUriAction(linkUri, nameof(linkUri));
        if (drawing.Elements.Count == 0) {
            throw new System.ArgumentException("Drawing scenes require at least one shape or text element.", nameof(drawing));
        }

        for (int i = 0; i < drawing.Shapes.Count; i++) {
            var item = drawing.Shapes[i];
            Guard.NotNull(item, nameof(drawing.Shapes));
            if (!allowClippedOverflow) {
                Guard.NonNegative(item.X, nameof(drawing.Shapes));
                Guard.NonNegative(item.Y, nameof(drawing.Shapes));
            }
            ValidateShapeDescriptor(item.Shape, allowPathOverflow: allowClippedOverflow);

            if (!allowClippedOverflow
                && (item.X + item.Shape.Width > drawing.Width || item.Y + item.Shape.Height > drawing.Height)) {
                throw new System.ArgumentOutOfRangeException(nameof(drawing), "Drawing scene shapes must fit inside the drawing width and height.");
            }
        }

        for (int i = 0; i < drawing.Elements.Count; i++) {
            var text = drawing.Elements[i] as OfficeDrawingText;
            if (text == null) {
                continue;
            }

            Guard.NotNull(text.Text, nameof(drawing.Elements));
            if (!allowClippedOverflow) {
                Guard.NonNegative(text.X, nameof(drawing.Elements));
                Guard.NonNegative(text.Y, nameof(drawing.Elements));
            }
            Guard.Positive(text.Width, nameof(drawing.Elements));
            Guard.Positive(text.Height, nameof(drawing.Elements));
            Guard.Positive(text.Font.Size, nameof(text.Font.Size));
            if (text.LineHeight.HasValue) {
                Guard.Positive(text.LineHeight.Value, nameof(text.LineHeight));
            }

            if (!allowClippedOverflow
                && (text.X + text.Width > drawing.Width || text.Y + text.Height > drawing.Height)) {
                throw new System.ArgumentOutOfRangeException(nameof(drawing), "Drawing scene text must fit inside the drawing width and height.");
            }
        }

        PdfDrawingStyle? drawingStyle = CreateDrawingStyle(alignment, spacingBefore, spacingAfter, style, "Drawing");
        if (drawingStyle != null) {
            ValidateDrawingStyle(drawingStyle, "Drawing");
        }

        return new DrawingBlock(drawing, drawingStyle, linkUri, linkContents, useDrawingSnapshot);
    }
}
