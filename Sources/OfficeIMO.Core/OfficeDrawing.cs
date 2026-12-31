using System.Collections.ObjectModel;

namespace OfficeIMO.Drawing;

/// <summary>
/// Dependency-free vector drawing canvas shared by OfficeIMO document packages.
/// Coordinates are expressed in the caller's layout unit and use a local top-left origin.
/// </summary>
public sealed partial class OfficeDrawing {
    private readonly List<OfficeDrawingShape> _shapes = new List<OfficeDrawingShape>();
    private readonly ReadOnlyCollection<OfficeDrawingShape> _shapesView;
    private readonly List<OfficeDrawingImage> _images = new List<OfficeDrawingImage>();
    private readonly ReadOnlyCollection<OfficeDrawingImage> _imagesView;
    private readonly List<OfficeDrawingImagePattern> _imagePatterns = new List<OfficeDrawingImagePattern>();
    private readonly ReadOnlyCollection<OfficeDrawingImagePattern> _imagePatternsView;
    private readonly List<OfficeDrawingElement> _elements = new List<OfficeDrawingElement>();
    private readonly ReadOnlyCollection<OfficeDrawingElement> _elementsView;
    private readonly HashSet<OfficeDrawingElement> _behindContentElements = new HashSet<OfficeDrawingElement>();
    private int _behindContentBatchDepth;

    /// <summary>Drawing width in the caller's layout unit.</summary>
    public double Width { get; }

    /// <summary>Drawing height in the caller's layout unit.</summary>
    public double Height { get; }

    /// <summary>Positioned shapes in paint order.</summary>
    public IReadOnlyList<OfficeDrawingShape> Shapes => _shapesView;

    /// <summary>Positioned images in paint order.</summary>
    public IReadOnlyList<OfficeDrawingImage> Images => _imagesView;

    /// <summary>Clipped image patterns in paint order.</summary>
    public IReadOnlyList<OfficeDrawingImagePattern> ImagePatterns => _imagePatternsView;

    /// <summary>Positioned drawing elements in paint order.</summary>
    public IReadOnlyList<OfficeDrawingElement> Elements => _elementsView;

    /// <summary>Creates a drawing canvas.</summary>
    public OfficeDrawing(double width, double height) {
        ValidatePositiveFinite(width, nameof(width));
        ValidatePositiveFinite(height, nameof(height));

        Width = width;
        Height = height;
        _shapesView = new ReadOnlyCollection<OfficeDrawingShape>(_shapes);
        _imagesView = new ReadOnlyCollection<OfficeDrawingImage>(_images);
        _imagePatternsView = new ReadOnlyCollection<OfficeDrawingImagePattern>(_imagePatterns);
        _elementsView = new ReadOnlyCollection<OfficeDrawingElement>(_elements);
    }

    /// <summary>Adds a shape at a local top-left coordinate and returns this drawing.</summary>
    public OfficeDrawing AddShape(OfficeShape shape, double x, double y) =>
        AppendShape(new OfficeDrawingShape(shape, x, y));

    /// <summary>Retains a private immutable shape snapshot; the adapter must never expose or edit the descriptor or its retained scene.</summary>
    internal OfficeDrawing AddShapeSnapshot(OfficeShape shape, double x, double y) =>
        AppendShape(new OfficeDrawingShape(shape, x, y, useShapeSnapshot: true));

    private OfficeDrawing AppendShape(OfficeDrawingShape shape) {
        if (shape.X < 0D || shape.Y < 0D || shape.X + shape.Shape.Width > Width || shape.Y + shape.Shape.Height > Height) {
            throw new ArgumentOutOfRangeException(nameof(shape), "Drawing shapes must fit inside the drawing bounds.");
        }

        _shapes.Add(shape);
        _elements.Add(shape);
        return this;
    }

    internal OfficeDrawing AddShapeForClippedRendering(OfficeShape shape, double x, double y) {
        var item = new OfficeDrawingShape(shape, x, y);
        _shapes.Add(item);
        _elements.Add(item);
        return this;
    }

    /// <summary>Adds a shape behind existing foreground content while keeping an initial page background underneath it.</summary>
    public OfficeDrawing AddShapeBehindContent(OfficeShape shape, double x, double y) {
        var item = new OfficeDrawingShape(shape, x, y);
        if (item.X < 0D || item.Y < 0D || item.X + item.Shape.Width > Width || item.Y + item.Shape.Height > Height) {
            throw new ArgumentOutOfRangeException(nameof(shape), "Drawing shapes must fit inside the drawing bounds.");
        }

        int elementIndex = AddBehindContentElement(item);
        if (_behindContentBatchDepth > 0) {
            _shapes.Add(item);
        } else {
            _shapes.Insert(GetTypedElementInsertIndex<OfficeDrawingShape>(elementIndex), item);
        }
        return this;
    }

    /// <summary>Adds text inside a local drawing rectangle and returns this drawing.</summary>
    public OfficeDrawing AddText(string text, double x, double y, double width, double height, OfficeFontInfo? font = null, OfficeColor? color = null, OfficeAlignment alignment = OfficeAlignment.Left, double? lineHeight = null, OfficeTextVerticalAlignment verticalAlignment = OfficeTextVerticalAlignment.Top, double rotationDegrees = 0D, double? rotationCenterX = null, double? rotationCenterY = null, bool wrapText = false, bool shrinkToFit = false, bool stackedText = false, bool flipHorizontal = false, bool flipVertical = false, OfficeTextPadding? padding = null, OfficeTextParagraphIndent? paragraphIndent = null) {
        return AddTextCore(text, x, y, width, height, font, color, alignment, lineHeight, verticalAlignment, rotationDegrees, rotationCenterX, rotationCenterY, wrapText, shrinkToFit, stackedText, flipHorizontal, flipVertical, padding, paragraphIndent, OfficeTextOverflowBehavior.Ellipsis, null, OfficeTextDecorationStyle.None, OfficeTextDecorationStyle.None, OfficeTextBaseline.Normal, allowOverflow: false);
    }

    /// <summary>Adds top-to-bottom text whose glyph substitutions and advances come from the selected shaping provider.</summary>
    public OfficeDrawing AddVerticalText(string text, double x, double y, double width, double height, OfficeFontInfo? font = null, OfficeColor? color = null) {
        var resolvedFont = font ?? OfficeFontInfo.Default;
        OfficeTextScriptGeometry geometry = OfficeTextScriptGeometry.Resolve(resolvedFont.Size, 0);
        var item = new OfficeDrawingText(
            text, x, y, width, height, resolvedFont, color, OfficeAlignment.Center, lineHeight: null,
            OfficeTextVerticalAlignment.Top, rotationDegrees: 0D, rotationCenterX: null, rotationCenterY: null,
            wrapText: false, shrinkToFit: false, stackedText: true, flipHorizontal: false, flipVertical: false,
            padding: null, paragraphIndent: null, OfficeTextOverflowBehavior.Ellipsis, textAdvanceWidth: null,
            OfficeTextDecorationStyle.None, OfficeTextDecorationStyle.None, OfficeTextBaseline.Normal,
            baselineLevel: 0, geometry.RenderedFontSize / resolvedFont.Size, geometry.BaselineOffset,
            decorationColor: null, featureSettings: null, fontPalette: null, OfficeTextDirection.TopToBottom);
        if (item.X < 0D || item.Y < 0D || item.X + item.Width > Width || item.Y + item.Height > Height) {
            throw new ArgumentOutOfRangeException(nameof(text), "Drawing text must fit inside the drawing bounds.");
        }
        _elements.Add(item);
        return this;
    }

    /// <summary>Adds text with typed decoration and baseline styling inside a local drawing rectangle.</summary>
    public OfficeDrawing AddStyledText(
        string text,
        double x,
        double y,
        double width,
        double height,
        OfficeFontInfo? font,
        OfficeColor? color,
        OfficeAlignment alignment,
        double? lineHeight,
        OfficeTextVerticalAlignment verticalAlignment,
        double rotationDegrees,
        double? rotationCenterX,
        double? rotationCenterY,
        bool wrapText,
        bool shrinkToFit,
        bool stackedText,
        bool flipHorizontal,
        bool flipVertical,
        OfficeTextPadding? padding,
        OfficeTextParagraphIndent? paragraphIndent,
        OfficeTextDecorationStyle underlineStyle,
        OfficeTextDecorationStyle strikethroughStyle,
        OfficeTextBaseline baseline) =>
        AddTextCore(text, x, y, width, height, font, color, alignment, lineHeight, verticalAlignment, rotationDegrees, rotationCenterX, rotationCenterY, wrapText, shrinkToFit, stackedText, flipHorizontal, flipVertical, padding, paragraphIndent, OfficeTextOverflowBehavior.Ellipsis, null, underlineStyle, strikethroughStyle, baseline, allowOverflow: false);

    /// <summary>Adds text with typed decoration and a cumulative script nesting level.</summary>
    public OfficeDrawing AddStyledText(
        string text,
        double x,
        double y,
        double width,
        double height,
        OfficeFontInfo? font,
        OfficeColor? color,
        OfficeAlignment alignment,
        double? lineHeight,
        OfficeTextVerticalAlignment verticalAlignment,
        double rotationDegrees,
        double? rotationCenterX,
        double? rotationCenterY,
        bool wrapText,
        bool shrinkToFit,
        bool stackedText,
        bool flipHorizontal,
        bool flipVertical,
        OfficeTextPadding? padding,
        OfficeTextParagraphIndent? paragraphIndent,
        OfficeTextDecorationStyle underlineStyle,
        OfficeTextDecorationStyle strikethroughStyle,
        OfficeTextBaseline baseline,
        int baselineLevel) =>
        AddTextCore(text, x, y, width, height, font, color, alignment, lineHeight, verticalAlignment, rotationDegrees, rotationCenterX, rotationCenterY, wrapText, shrinkToFit, stackedText, flipHorizontal, flipVertical, padding, paragraphIndent, OfficeTextOverflowBehavior.Ellipsis, null, underlineStyle, strikethroughStyle, baseline, baselineLevel, allowOverflow: false);

    internal OfficeDrawing AddStyledText(
        string text, double x, double y, double width, double height, OfficeFontInfo? font, OfficeColor? color,
        OfficeAlignment alignment, double? lineHeight, OfficeTextVerticalAlignment verticalAlignment,
        double rotationDegrees, double? rotationCenterX, double? rotationCenterY, bool wrapText, bool shrinkToFit,
        bool stackedText, bool flipHorizontal, bool flipVertical, OfficeTextPadding? padding,
        OfficeTextParagraphIndent? paragraphIndent, OfficeTextDecorationStyle underlineStyle,
        OfficeTextDecorationStyle strikethroughStyle, OfficeTextBaseline baseline, int baselineLevel,
        double baselineScale, double baselineOffset, OfficeColor? decorationColor = null,
        OfficeTextFeatureSettings? featureSettings = null, string? fontPalette = null) =>
        AddTextCore(text, x, y, width, height, font, color, alignment, lineHeight, verticalAlignment, rotationDegrees,
            rotationCenterX, rotationCenterY, wrapText, shrinkToFit, stackedText, flipHorizontal, flipVertical, padding,
            paragraphIndent, OfficeTextOverflowBehavior.Ellipsis, null, underlineStyle, strikethroughStyle, baseline,
            baselineLevel, baselineScale, baselineOffset, decorationColor, featureSettings, fontPalette, allowOverflow: false);

    /// <summary>
    /// Adds an already-positioned single text run with an explicit resolved glyph advance.
    /// </summary>
    /// <param name="text">Text content to draw.</param>
    /// <param name="x">Horizontal frame position in drawing units.</param>
    /// <param name="y">Vertical frame position in drawing units.</param>
    /// <param name="width">Clipping frame width in drawing units.</param>
    /// <param name="height">Clipping frame height in drawing units.</param>
    /// <param name="font">Optional font descriptor.</param>
    /// <param name="color">Optional text color.</param>
    /// <param name="alignment">Horizontal alignment inside the frame.</param>
    /// <param name="lineHeight">Optional resolved line height.</param>
    /// <param name="textAdvanceWidth">Resolved horizontal glyph advance, or <see langword="null"/> to use <paramref name="width"/>.</param>
    /// <returns>The current drawing.</returns>
#pragma warning disable RS0027 // Overloads differ by required parameters; optional ones stay last.
    public OfficeDrawing AddPositionedText(string text, double x, double y, double width, double height, OfficeFontInfo? font = null, OfficeColor? color = null, OfficeAlignment alignment = OfficeAlignment.Left, double? lineHeight = null, double? textAdvanceWidth = null) =>
#pragma warning restore RS0027
        AddTextCore(text, x, y, width, height, font, color, alignment, lineHeight, OfficeTextVerticalAlignment.Top, 0D, null, null, false, false, false, false, false, null, null, OfficeTextOverflowBehavior.Clip, textAdvanceWidth ?? width, OfficeTextDecorationStyle.None, OfficeTextDecorationStyle.None, OfficeTextBaseline.Normal, allowOverflow: false);

    /// <summary>Adds an already-positioned text run with typed decoration and baseline styling.</summary>
    public OfficeDrawing AddPositionedText(
        string text,
        double x,
        double y,
        double width,
        double height,
        OfficeFontInfo? font,
        OfficeColor? color,
        OfficeAlignment alignment,
        double? lineHeight,
        double? textAdvanceWidth,
        OfficeTextDecorationStyle underlineStyle,
        OfficeTextDecorationStyle strikethroughStyle,
        OfficeTextBaseline baseline) =>
        AddTextCore(text, x, y, width, height, font, color, alignment, lineHeight, OfficeTextVerticalAlignment.Top, 0D, null, null, false, false, false, false, false, null, null, OfficeTextOverflowBehavior.Clip, textAdvanceWidth ?? width, underlineStyle, strikethroughStyle, baseline, allowOverflow: false);

    /// <summary>Adds an already-positioned text run with typed decoration and a cumulative script nesting level.</summary>
    public OfficeDrawing AddPositionedText(
        string text,
        double x,
        double y,
        double width,
        double height,
        OfficeFontInfo? font,
        OfficeColor? color,
        OfficeAlignment alignment,
        double? lineHeight,
        double? textAdvanceWidth,
        OfficeTextDecorationStyle underlineStyle,
        OfficeTextDecorationStyle strikethroughStyle,
        OfficeTextBaseline baseline,
        int baselineLevel) =>
        AddTextCore(text, x, y, width, height, font, color, alignment, lineHeight, OfficeTextVerticalAlignment.Top, 0D, null, null, false, false, false, false, false, null, null, OfficeTextOverflowBehavior.Clip, textAdvanceWidth ?? width, underlineStyle, strikethroughStyle, baseline, baselineLevel, allowOverflow: false);

    internal OfficeDrawing AddPositionedText(
        string text, double x, double y, double width, double height, OfficeFontInfo? font, OfficeColor? color,
        OfficeAlignment alignment, double? lineHeight, double? textAdvanceWidth,
        OfficeTextDecorationStyle underlineStyle, OfficeTextDecorationStyle strikethroughStyle,
        OfficeTextBaseline baseline, int baselineLevel, double baselineScale, double baselineOffset,
        OfficeColor? decorationColor = null, OfficeTextFeatureSettings? featureSettings = null,
        string? fontPalette = null) =>
        AddTextCore(text, x, y, width, height, font, color, alignment, lineHeight, OfficeTextVerticalAlignment.Top, 0D,
            null, null, false, false, false, false, false, null, null, OfficeTextOverflowBehavior.Clip,
            textAdvanceWidth ?? width, underlineStyle, strikethroughStyle, baseline, baselineLevel, baselineScale,
            baselineOffset, decorationColor, featureSettings, fontPalette, allowOverflow: false);

    private OfficeDrawing AddTextCore(string text, double x, double y, double width, double height, OfficeFontInfo? font, OfficeColor? color, OfficeAlignment alignment, double? lineHeight, OfficeTextVerticalAlignment verticalAlignment, double rotationDegrees, double? rotationCenterX, double? rotationCenterY, bool wrapText, bool shrinkToFit, bool stackedText, bool flipHorizontal, bool flipVertical, OfficeTextPadding? padding, OfficeTextParagraphIndent? paragraphIndent, OfficeTextOverflowBehavior overflowBehavior, double? textAdvanceWidth, OfficeTextDecorationStyle underlineStyle, OfficeTextDecorationStyle strikethroughStyle, OfficeTextBaseline baseline, bool allowOverflow) {
        var item = new OfficeDrawingText(text, x, y, width, height, font, color, alignment, lineHeight, verticalAlignment, rotationDegrees, rotationCenterX, rotationCenterY, wrapText, shrinkToFit, stackedText, flipHorizontal, flipVertical, padding, paragraphIndent, overflowBehavior, textAdvanceWidth, underlineStyle, strikethroughStyle, baseline);
        if (!allowOverflow && (item.X < 0D || item.Y < 0D || item.X + item.Width > Width || item.Y + item.Height > Height)) {
            throw new ArgumentOutOfRangeException(nameof(text), "Drawing text must fit inside the drawing bounds.");
        }

        _elements.Add(item);
        return this;
    }

    private OfficeDrawing AddTextCore(string text, double x, double y, double width, double height, OfficeFontInfo? font, OfficeColor? color, OfficeAlignment alignment, double? lineHeight, OfficeTextVerticalAlignment verticalAlignment, double rotationDegrees, double? rotationCenterX, double? rotationCenterY, bool wrapText, bool shrinkToFit, bool stackedText, bool flipHorizontal, bool flipVertical, OfficeTextPadding? padding, OfficeTextParagraphIndent? paragraphIndent, OfficeTextOverflowBehavior overflowBehavior, double? textAdvanceWidth, OfficeTextDecorationStyle underlineStyle, OfficeTextDecorationStyle strikethroughStyle, OfficeTextBaseline baseline, int baselineLevel, bool allowOverflow) {
        var item = new OfficeDrawingText(text, x, y, width, height, font, color, alignment, lineHeight, verticalAlignment, rotationDegrees, rotationCenterX, rotationCenterY, wrapText, shrinkToFit, stackedText, flipHorizontal, flipVertical, padding, paragraphIndent, overflowBehavior, textAdvanceWidth, underlineStyle, strikethroughStyle, baseline, baselineLevel);
        if (!allowOverflow && (item.X < 0D || item.Y < 0D || item.X + item.Width > Width || item.Y + item.Height > Height)) {
            throw new ArgumentOutOfRangeException(nameof(text), "Drawing text must fit inside the drawing bounds.");
        }

        _elements.Add(item);
        return this;
    }

    private OfficeDrawing AddTextCore(string text, double x, double y, double width, double height, OfficeFontInfo? font, OfficeColor? color, OfficeAlignment alignment, double? lineHeight, OfficeTextVerticalAlignment verticalAlignment, double rotationDegrees, double? rotationCenterX, double? rotationCenterY, bool wrapText, bool shrinkToFit, bool stackedText, bool flipHorizontal, bool flipVertical, OfficeTextPadding? padding, OfficeTextParagraphIndent? paragraphIndent, OfficeTextOverflowBehavior overflowBehavior, double? textAdvanceWidth, OfficeTextDecorationStyle underlineStyle, OfficeTextDecorationStyle strikethroughStyle, OfficeTextBaseline baseline, int baselineLevel, double baselineScale, double baselineOffset, OfficeColor? decorationColor, OfficeTextFeatureSettings? featureSettings, string? fontPalette, bool allowOverflow, OfficeTextDirection textDirection = OfficeTextDirection.Auto, bool clipToFrame = true) {
        var item = new OfficeDrawingText(text, x, y, width, height, font, color, alignment, lineHeight, verticalAlignment,
            rotationDegrees, rotationCenterX, rotationCenterY, wrapText, shrinkToFit, stackedText, flipHorizontal, flipVertical,
            padding, paragraphIndent, overflowBehavior, textAdvanceWidth, underlineStyle, strikethroughStyle, baseline,
            baselineLevel, baselineScale, baselineOffset, decorationColor, featureSettings, fontPalette, textDirection) {
            ClipToFrame = clipToFrame
        };
        if (!allowOverflow && (item.X < 0D || item.Y < 0D || item.X + item.Width > Width || item.Y + item.Height > Height)) {
            throw new ArgumentOutOfRangeException(nameof(text), "Drawing text must fit inside the drawing bounds.");
        }
        _elements.Add(item);
        return this;
    }

    /// <summary>Adds text behind existing foreground content while keeping an initial page background underneath it.</summary>
    public OfficeDrawing AddTextBehindContent(string text, double x, double y, double width, double height, OfficeFontInfo? font = null, OfficeColor? color = null, OfficeAlignment alignment = OfficeAlignment.Left, double? lineHeight = null, OfficeTextVerticalAlignment verticalAlignment = OfficeTextVerticalAlignment.Top, double rotationDegrees = 0D, double? rotationCenterX = null, double? rotationCenterY = null, bool wrapText = false, bool shrinkToFit = false, bool stackedText = false, bool flipHorizontal = false, bool flipVertical = false, OfficeTextPadding? padding = null, OfficeTextParagraphIndent? paragraphIndent = null) {
        var item = new OfficeDrawingText(text, x, y, width, height, font, color, alignment, lineHeight, verticalAlignment, rotationDegrees, rotationCenterX, rotationCenterY, wrapText, shrinkToFit, stackedText, flipHorizontal, flipVertical, padding, paragraphIndent);
        if (item.X < 0D || item.Y < 0D || item.X + item.Width > Width || item.Y + item.Height > Height) {
            throw new ArgumentOutOfRangeException(nameof(text), "Drawing text must fit inside the drawing bounds.");
        }

        AddBehindContentElement(item);
        return this;
    }

    /// <summary>Adds rich text inside a local drawing rectangle and returns this drawing.</summary>
    public OfficeDrawing AddRichText(IReadOnlyList<OfficeRichTextRun> runs, double x, double y, double width, double height, OfficeAlignment alignment = OfficeAlignment.Left, double? lineHeight = null, OfficeTextVerticalAlignment verticalAlignment = OfficeTextVerticalAlignment.Top, double rotationDegrees = 0D, double? rotationCenterX = null, double? rotationCenterY = null, bool wrapText = true, bool shrinkToFit = false, bool flipHorizontal = false, bool flipVertical = false, OfficeTextPadding? padding = null, OfficeTextParagraphIndent? paragraphIndent = null) {
        var item = new OfficeDrawingRichText(runs, x, y, width, height, alignment, lineHeight, verticalAlignment, rotationDegrees, rotationCenterX, rotationCenterY, wrapText, shrinkToFit, flipHorizontal, flipVertical, padding, paragraphIndent);
        if (item.X + item.Width > Width || item.Y + item.Height > Height) {
            throw new ArgumentOutOfRangeException(nameof(runs), "Drawing rich text must fit inside the drawing bounds.");
        }

        _elements.Add(item);
        return this;
    }

    /// <summary>Adds rich text behind existing foreground content while keeping an initial page background underneath it.</summary>
    public OfficeDrawing AddRichTextBehindContent(IReadOnlyList<OfficeRichTextRun> runs, double x, double y, double width, double height, OfficeAlignment alignment = OfficeAlignment.Left, double? lineHeight = null, OfficeTextVerticalAlignment verticalAlignment = OfficeTextVerticalAlignment.Top, double rotationDegrees = 0D, double? rotationCenterX = null, double? rotationCenterY = null, bool wrapText = true, bool shrinkToFit = false, bool flipHorizontal = false, bool flipVertical = false, OfficeTextPadding? padding = null, OfficeTextParagraphIndent? paragraphIndent = null) {
        var item = new OfficeDrawingRichText(runs, x, y, width, height, alignment, lineHeight, verticalAlignment, rotationDegrees, rotationCenterX, rotationCenterY, wrapText, shrinkToFit, flipHorizontal, flipVertical, padding, paragraphIndent);
        if (item.X + item.Width > Width || item.Y + item.Height > Height) {
            throw new ArgumentOutOfRangeException(nameof(runs), "Drawing rich text must fit inside the drawing bounds.");
        }

        AddBehindContentElement(item);
        return this;
    }

    /// <summary>
    /// Adds an image using a shared placement/crop/transform projection and returns this drawing. <paramref name="options"/>
    /// sets the accessibility text, opacity, interpolation, an optional clip and whether the image goes behind existing content.
    /// </summary>
    /// <param name="bytes">Encoded source image.</param>
    /// <param name="contentType">Content type (MIME type) of <paramref name="bytes"/>, or null to detect it.</param>
    /// <param name="projection">Destination placement, crop, rotation and flip.</param>
    /// <param name="options">Optional placement and accessibility settings.</param>
    /// <returns>This drawing.</returns>
    public OfficeDrawing AddImage(byte[] bytes, string? contentType, OfficeImageProjection projection, OfficeDrawingImageOptions? options = null) {
        options ??= DefaultImageOptions;
        if (options.ClipPath != null) {
            if (options.BehindContent) {
                throw new ArgumentException("An image can be clipped or placed behind content, not both.", nameof(options));
            }
            return AddClippedImageCore(bytes, contentType, projection, options.Interpolate, options.ClipX, options.ClipY,
                options.ClipPath, options.EffectiveAltText, options.Opacity, useDataSnapshot: false, options.AltTextTitle, options.Decorative);
        }
        if (options.BehindContent) {
            return AddImageBehindContentCore(bytes, contentType, projection, options, allowOverflow: false);
        }
        return AddImageCore(bytes, contentType, projection, options.EffectiveAltText, options.Opacity, options.Interpolate,
            allowOverflow: false, useDataSnapshot: false, options.AltTextTitle, options.Decorative);
    }

    private static readonly OfficeDrawingImageOptions DefaultImageOptions = new OfficeDrawingImageOptions();

    internal OfficeDrawing AddImageShared(byte[] bytes, string? contentType, OfficeImageProjection projection,
        string? altText = null, double opacity = 1D) {
        return AddImageCore(bytes, contentType, projection, altText, opacity, interpolate: true,
            allowOverflow: false, useDataSnapshot: true);
    }

    internal OfficeDrawing AddImageSharedWithInterpolation(byte[] bytes, string? contentType, OfficeImageProjection projection,
        bool interpolate, string? altText = null, double opacity = 1D, bool softMasked = false) {
        return AddImageCore(bytes, contentType, projection, altText, opacity, interpolate,
            allowOverflow: false, useDataSnapshot: true, softMasked: softMasked);
    }

    internal OfficeDrawing AddClippedImageSharedWithInterpolation(byte[] bytes, string? contentType, OfficeImageProjection projection, bool interpolate, double clipX, double clipY, OfficeClipPath clipPath, string? altText = null, double opacity = 1D, bool softMasked = false) =>
        AddClippedImageCore(bytes, contentType, projection, interpolate, clipX, clipY, clipPath, altText, opacity, useDataSnapshot: true, softMasked: softMasked);

    private OfficeDrawing AddClippedImageCore(byte[] bytes, string? contentType, OfficeImageProjection projection, bool interpolate, double clipX, double clipY, OfficeClipPath clipPath, string? altText, double opacity, bool useDataSnapshot,
        string? altTextTitle = null, bool decorative = false, bool softMasked = false) {
        ArgumentNullException.ThrowIfNull(clipPath);

        ValidateFiniteNonNegative(clipX, nameof(clipX));
        ValidateFiniteNonNegative(clipY, nameof(clipY));
        if (EndsBeyond(clipX, clipPath.Width, Width) || EndsBeyond(clipY, clipPath.Height, Height)) {
            throw new ArgumentOutOfRangeException(nameof(clipPath), "Image clip must fit inside the drawing bounds.");
        }

        var clipped = new OfficeDrawing(Math.Max(0.01D, clipPath.Width), Math.Max(0.01D, clipPath.Height));
        clipped.AddImageCore(bytes, contentType, projection.Translate(-clipX, -clipY), altText, opacity, interpolate, allowOverflow: true, useDataSnapshot: useDataSnapshot,
            altTextTitle, decorative, softMasked);
        return AddClippedDrawing(clipped, clipX, clipY, clipPath);
    }

    /// <summary>Adds text clipped by a drawing-local clipping path.</summary>
    public OfficeDrawing AddClippedText(string text, double x, double y, double width, double height, double clipX, double clipY, OfficeClipPath clipPath, OfficeFontInfo? font = null, OfficeColor? color = null, OfficeAlignment alignment = OfficeAlignment.Left, double? lineHeight = null, OfficeTextVerticalAlignment verticalAlignment = OfficeTextVerticalAlignment.Top, double rotationDegrees = 0D, double? rotationCenterX = null, double? rotationCenterY = null, bool wrapText = false, bool shrinkToFit = false, bool stackedText = false, bool flipHorizontal = false, bool flipVertical = false, OfficeTextPadding? padding = null, OfficeTextParagraphIndent? paragraphIndent = null) {
        ArgumentNullException.ThrowIfNull(clipPath);

        ValidateFiniteNonNegative(clipX, nameof(clipX));
        ValidateFiniteNonNegative(clipY, nameof(clipY));
        if (EndsBeyond(clipX, clipPath.Width, Width) || EndsBeyond(clipY, clipPath.Height, Height)) {
            throw new ArgumentOutOfRangeException(nameof(clipPath), "Text clip must fit inside the drawing bounds.");
        }

        var clipped = new OfficeDrawing(Math.Max(0.01D, clipPath.Width), Math.Max(0.01D, clipPath.Height));
        clipped.AddTextCore(
            text,
            x - clipX,
            y - clipY,
            width,
            height,
            font,
            color,
            alignment,
            lineHeight,
            verticalAlignment,
            rotationDegrees,
            rotationCenterX.HasValue ? rotationCenterX.Value - clipX : null,
            rotationCenterY.HasValue ? rotationCenterY.Value - clipY : null,
            wrapText,
            shrinkToFit,
            stackedText,
            flipHorizontal,
            flipVertical,
            padding,
            paragraphIndent,
            OfficeTextOverflowBehavior.Ellipsis,
            null,
            OfficeTextDecorationStyle.None,
            OfficeTextDecorationStyle.None,
            OfficeTextBaseline.Normal,
            allowOverflow: true);
        return AddClippedDrawing(clipped, clipX, clipY, clipPath);
    }

    /// <summary>
    /// Adds an already-positioned single text run clipped by a drawing-local clipping path.
    /// The clipping frame is independent from the resolved glyph advance retained for rendering.
    /// </summary>
    /// <param name="text">Text content to draw.</param>
    /// <param name="x">Horizontal frame position in drawing units.</param>
    /// <param name="y">Vertical frame position in drawing units.</param>
    /// <param name="width">Text frame width in drawing units.</param>
    /// <param name="height">Text frame height in drawing units.</param>
    /// <param name="clipX">Horizontal clip position in drawing units.</param>
    /// <param name="clipY">Vertical clip position in drawing units.</param>
    /// <param name="clipPath">Clip path relative to <paramref name="clipX"/> and <paramref name="clipY"/>.</param>
    /// <param name="font">Optional font descriptor.</param>
    /// <param name="color">Optional text color.</param>
    /// <param name="alignment">Horizontal alignment inside the frame.</param>
    /// <param name="lineHeight">Optional resolved line height.</param>
    /// <param name="textAdvanceWidth">Resolved horizontal glyph advance, or <see langword="null"/> to use <paramref name="width"/>.</param>
    /// <returns>The current drawing.</returns>
#pragma warning disable RS0026 // Overloads differ by required parameters; optional ones stay last.
    public OfficeDrawing AddClippedPositionedText(
#pragma warning restore RS0026
        string text,
        double x,
        double y,
        double width,
        double height,
        double clipX,
        double clipY,
        OfficeClipPath clipPath,
        OfficeFontInfo? font = null,
        OfficeColor? color = null,
        OfficeAlignment alignment = OfficeAlignment.Left,
        double? lineHeight = null,
        double? textAdvanceWidth = null) {
        ArgumentNullException.ThrowIfNull(clipPath);

        ValidateFiniteNonNegative(clipX, nameof(clipX));
        ValidateFiniteNonNegative(clipY, nameof(clipY));
        if (EndsBeyond(clipX, clipPath.Width, Width) || EndsBeyond(clipY, clipPath.Height, Height)) {
            throw new ArgumentOutOfRangeException(nameof(clipPath), "Text clip must fit inside the drawing bounds.");
        }

        var clipped = new OfficeDrawing(Math.Max(0.01D, clipPath.Width), Math.Max(0.01D, clipPath.Height));
        clipped.AddTextCore(
            text,
            x - clipX,
            y - clipY,
            width,
            height,
            font,
            color,
            alignment,
            lineHeight,
            OfficeTextVerticalAlignment.Top,
            0D,
            null,
            null,
            false,
            false,
            false,
            false,
            false,
            null,
            null,
            OfficeTextOverflowBehavior.Clip,
            textAdvanceWidth ?? width,
            OfficeTextDecorationStyle.None,
            OfficeTextDecorationStyle.None,
            OfficeTextBaseline.Normal,
            allowOverflow: true);
        return AddClippedDrawing(clipped, clipX, clipY, clipPath);
    }

    private OfficeDrawing AddImageCore(byte[] bytes, string? contentType, OfficeImageProjection projection,
        string? altText, double opacity, bool interpolate, bool allowOverflow, bool useDataSnapshot = false,
        string? altTextTitle = null, bool decorative = false, bool softMasked = false) {
        var item = new OfficeDrawingImage(bytes, contentType, projection, altText, opacity,
            interpolate, useDataSnapshot, altTextTitle, decorative) { IsSoftMasked = softMasked };
        (double left, double top, double right, double bottom) = item.Projection.GetDestinationBounds();
        if (!allowOverflow && (left < 0D || top < 0D || right > Width || bottom > Height)) {
            throw new ArgumentOutOfRangeException(nameof(projection), "Drawing images must fit inside the drawing bounds.");
        }

        _images.Add(item);
        _elements.Add(item);
        return this;
    }

    private OfficeDrawing AddImageBehindContentCore(byte[] bytes, string? contentType, OfficeImageProjection projection, OfficeDrawingImageOptions options, bool allowOverflow) {
        var item = new OfficeDrawingImage(bytes, contentType, projection, options.EffectiveAltText, options.Opacity,
            options.Interpolate, useDataSnapshot: false, options.AltTextTitle, options.Decorative);
        (double left, double top, double right, double bottom) = item.Projection.GetDestinationBounds();
        if (!allowOverflow && (left < 0D || top < 0D || right > Width || bottom > Height)) {
            throw new ArgumentOutOfRangeException(nameof(projection), "Drawing images must fit inside the drawing bounds.");
        }

        int elementIndex = AddBehindContentElement(item);
        if (_behindContentBatchDepth > 0) {
            _images.Add(item);
        } else {
            _images.Insert(GetTypedElementInsertIndex<OfficeDrawingImage>(elementIndex), item);
        }
        return this;
    }

    /// <summary>Adds all elements from another drawing at a local destination offset and returns this drawing.</summary>
    public OfficeDrawing AddDrawing(OfficeDrawing drawing, double x, double y) {
        return AddDrawingCore(drawing, x, y, null);
    }

    /// <summary>Adds all elements from another drawing at a local destination offset with a shared frame transform.</summary>
    public OfficeDrawing AddDrawing(OfficeDrawing drawing, double x, double y, OfficeImageFrameTransform frameTransform) {
        return AddDrawingCore(drawing, x, y, frameTransform);
    }

    /// <summary>Adds another drawing as one affine-transformed, isolated opacity group.</summary>
    public OfficeDrawing AddEffectDrawing(OfficeDrawing drawing, OfficeTransform transform, double opacity = 1D) {
        ArgumentNullException.ThrowIfNull(drawing);
        Fonts.AddRange(drawing.Fonts);
        _elements.Add(new OfficeDrawingEffectGroup(drawing, transform, opacity));
        return this;
    }

    /// <summary>Adds another drawing as one affine-transformed group with managed blending and an optional vector soft mask.</summary>
    public OfficeDrawing AddEffectDrawing(
        OfficeDrawing drawing,
        OfficeTransform transform,
        OfficeBlendMode blendMode,
        OfficeDrawingSoftMask? softMask = null,
        double opacity = 1D) {
        ArgumentNullException.ThrowIfNull(drawing);
        Fonts.AddRange(drawing.Fonts);
        if (softMask != null) Fonts.AddRange(softMask.InnerDrawing.Fonts);
        _elements.Add(new OfficeDrawingEffectGroup(drawing, transform, blendMode, softMask, opacity));
        return this;
    }

    /// <summary>Adds a non-painting interactive link rectangle to the drawing scene.</summary>
    /// <param name="uri">Web, mail, telephone or local fragment target.</param>
    /// <param name="x">Left coordinate in drawing units.</param>
    /// <param name="y">Top coordinate in drawing units.</param>
    /// <param name="width">Interactive width in drawing units.</param>
    /// <param name="height">Interactive height in drawing units.</param>
    /// <param name="altText">Optional text that describes the link target for assistive technology.</param>
    /// <param name="altTextTitle">Optional short accessible title.</param>
    public OfficeDrawing AddHyperlink(string uri, double x, double y, double width, double height, string? altText = null, string? altTextTitle = null) {
        var item = new OfficeDrawingLink(uri, x, y, width, height, altText, altTextTitle);
        if (x < 0D || y < 0D || x + width > Width || y + height > Height) {
            throw new ArgumentOutOfRangeException(nameof(width), "Drawing links must fit inside the drawing bounds.");
        }
        _elements.Add(item);
        return this;
    }

    /// <summary>Adds another drawing as a clipped nested group at a local destination offset.</summary>
    public OfficeDrawing AddClippedDrawing(OfficeDrawing drawing, double x, double y, OfficeClipPath clipPath) {
        return AddClippedDrawingCore(drawing, x, y, clipPath, 0D, 0D, null);
    }

    /// <summary>Adds another drawing as a clipped nested group at a local destination offset with a shared frame transform.</summary>
    public OfficeDrawing AddClippedDrawing(OfficeDrawing drawing, double x, double y, OfficeClipPath clipPath, OfficeImageFrameTransform frameTransform) {
        return AddClippedDrawingCore(drawing, x, y, clipPath, 0D, 0D, frameTransform);
    }

    /// <summary>Adds another drawing as a clipped group with an independent content offset.</summary>
    public OfficeDrawing AddClippedDrawing(OfficeDrawing drawing, double x, double y, OfficeClipPath clipPath, double contentOffsetX, double contentOffsetY) {
        return AddClippedDrawingCore(drawing, x, y, clipPath, contentOffsetX, contentOffsetY, null);
    }

    /// <summary>Adds another drawing as a clipped group with independent content offset and frame transform.</summary>
    public OfficeDrawing AddClippedDrawing(OfficeDrawing drawing, double x, double y, OfficeClipPath clipPath, double contentOffsetX, double contentOffsetY, OfficeImageFrameTransform frameTransform) {
        return AddClippedDrawingCore(drawing, x, y, clipPath, contentOffsetX, contentOffsetY, frameTransform);
    }

    private OfficeDrawing AddClippedDrawingCore(OfficeDrawing drawing, double x, double y, OfficeClipPath clipPath, double contentOffsetX, double contentOffsetY, OfficeImageFrameTransform? frameTransform) {
        ArgumentNullException.ThrowIfNull(drawing);

        ArgumentNullException.ThrowIfNull(clipPath);

        ValidateFiniteNonNegative(x, nameof(x));
        ValidateFiniteNonNegative(y, nameof(y));
        if (EndsBeyond(x, clipPath.Width, Width) || EndsBeyond(y, clipPath.Height, Height)) {
            throw new ArgumentOutOfRangeException(nameof(clipPath), "Nested drawing clip must fit inside the drawing bounds.");
        }

        Fonts.AddRange(drawing.Fonts);
        _elements.Add(new OfficeDrawingGroup(drawing, x, y, clipPath, contentOffsetX, contentOffsetY, frameTransform));
        return this;
    }

    private OfficeDrawing AddDrawingCore(OfficeDrawing drawing, double x, double y, OfficeImageFrameTransform? frameTransform) {
        return AddDrawingCore(drawing, x, y, frameTransform, allowOverflow: false);
    }

    /// <summary>Adds a shape at the origin without a copy. Its geometry, line and effects can lie beyond the drawing.</summary>
    internal OfficeDrawing AddShapeForRendering(OfficeShape shape) {
        var item = new OfficeDrawingShape(shape, 0D, 0D, useShapeSnapshot: true);
        _shapes.Add(item);
        _elements.Add(item);
        return this;
    }

    internal OfficeDrawing AddDrawingForClippedRendering(OfficeDrawing drawing, double x, double y, OfficeImageFrameTransform? frameTransform) {
        return AddDrawingCore(drawing, x, y, frameTransform, allowOverflow: true);
    }

    internal OfficeDrawing AddClippedDrawingForRendering(OfficeDrawing drawing, double x, double y, OfficeClipPath clipPath, double contentOffsetX, double contentOffsetY) {
        ArgumentNullException.ThrowIfNull(drawing);
        ArgumentNullException.ThrowIfNull(clipPath);
        ValidateFinite(x, nameof(x));
        ValidateFinite(y, nameof(y));
        ValidateFinite(contentOffsetX, nameof(contentOffsetX));
        ValidateFinite(contentOffsetY, nameof(contentOffsetY));
        Fonts.AddRange(drawing.Fonts);
        _elements.Add(new OfficeDrawingGroup(drawing, x, y, clipPath, contentOffsetX, contentOffsetY));
        return this;
    }

    private OfficeDrawing AddDrawingCore(OfficeDrawing drawing, double x, double y, OfficeImageFrameTransform? frameTransform, bool allowOverflow) {
        ArgumentNullException.ThrowIfNull(drawing);

        if (allowOverflow) {
            ValidateFinite(x, nameof(x));
            ValidateFinite(y, nameof(y));
        } else {
            ValidateFiniteNonNegative(x, nameof(x));
            ValidateFiniteNonNegative(y, nameof(y));
        }
        if (!allowOverflow && (x + drawing.Width > Width || y + drawing.Height > Height)) {
            throw new ArgumentOutOfRangeException(nameof(drawing), "Nested drawing content must fit inside the drawing bounds.");
        }

        if (drawing.PostCompositionColorTransform != null) {
            AddNestedGroupElement(drawing, x, y, OfficeClipPath.Rectangle(drawing.Width, drawing.Height),
                0D, 0D, frameTransform, allowOverflow);
            return this;
        }

        if (!allowOverflow && frameTransform.HasValue && frameTransform.Value.HasTransform && ContainsImagePattern(drawing)) {
            AddNestedGroupElement(drawing, x, y, OfficeClipPath.Rectangle(drawing.Width, drawing.Height), 0D, 0D, frameTransform, allowOverflow);
            return this;
        }

        Fonts.AddRange(drawing.Fonts);
        for (int i = 0; i < drawing.Elements.Count; i++) {
            OfficeDrawingElement element = drawing.Elements[i];
            int firstAddedElement = _elements.Count;
            if (element is OfficeDrawingShape shape) {
                AddNestedShape(shape, x, y, frameTransform, allowOverflow);
            } else if (element is OfficeDrawingText text) {
                AddNestedText(text, x, y, frameTransform, allowOverflow);
            } else if (element is OfficeDrawingRichText richText) {
                AddNestedRichText(richText, x, y, frameTransform, allowOverflow);
            } else if (element is OfficeDrawingImage image) {
                AddNestedImage(image, x, y, frameTransform, allowOverflow);
            } else if (element is OfficeDrawingImagePattern imagePattern) {
                AddNestedImagePattern(imagePattern, x, y, frameTransform, allowOverflow);
            } else if (element is OfficeDrawingTilingPattern tilingPattern) {
                AddNestedTilingPattern(tilingPattern, x, y, frameTransform, allowOverflow);
            } else if (element is OfficeDrawingEffectGroup effectGroup) {
                OfficeTransform translatedTransform = effectGroup.Transform.Then(OfficeTransform.Translate(x, y));
                if (frameTransform.HasValue && frameTransform.Value.HasTransform) {
                    translatedTransform = translatedTransform.Then(frameTransform.Value.CreateDestinationTransform());
                }
                if (SharesNestedContent) {
                    _elements.Add(effectGroup.ShareAt(translatedTransform));
                    continue;
                }
                AddEffectDrawing(effectGroup.InnerDrawing, translatedTransform, effectGroup.BlendMode, effectGroup.SoftMask, effectGroup.Opacity);
                ((OfficeDrawingEffectGroup)_elements[_elements.Count - 1]).UnfilteredGeometryBounds = effectGroup.UnfilteredGeometryBounds;
                ((OfficeDrawingEffectGroup)_elements[_elements.Count - 1]).IsSvgMarkerPaint = effectGroup.IsSvgMarkerPaint;
                ((OfficeDrawingEffectGroup)_elements[_elements.Count - 1]).HasCompleteLocalPaintBounds = effectGroup.HasCompleteLocalPaintBounds;
            } else if (element is OfficeDrawingLink link) {
                double linkX = link.X + x;
                double linkY = link.Y + y;
                if (!allowOverflow && (linkX < 0D || linkY < 0D || linkX + link.Width > Width || linkY + link.Height > Height)) {
                    throw new ArgumentOutOfRangeException(nameof(drawing), "Nested drawing links must fit inside the drawing bounds.");
                }
                _elements.Add(new OfficeDrawingLink(link.Uri, linkX, linkY, link.Width, link.Height, link.AltText, link.AltTextTitle));
            } else if (element is OfficeDrawingGroup group) {
                AddNestedGroup(group, x, y, frameTransform, allowOverflow);
            }
            for (int added = firstAddedElement; added < _elements.Count; added++) {
                _elements[added].SourceElementIds = element.SourceElementIds;
                _elements[added].SourcePaintOrder = element.SourcePaintOrder;
                _elements[added].SourceTextKey = element.SourceTextKey;
            }
        }

        return this;
    }

    private void AddNestedShape(OfficeDrawingShape drawingShape, double offsetX, double offsetY, OfficeImageFrameTransform? frameTransform, bool allowOverflow) {
        double x = offsetX + drawingShape.X;
        double y = offsetY + drawingShape.Y;
        bool hasFrame = frameTransform.HasValue && frameTransform.Value.HasTransform;
        if (SharesNestedContent && allowOverflow && !hasFrame) {
            var shared = new OfficeDrawingShape(drawingShape.Shape, x, y, useShapeSnapshot: true);
            _shapes.Add(shared);
            _elements.Add(shared);
            return;
        }
        OfficeShape shape = drawingShape.Shape.Clone();
        if (hasFrame) {
            OfficeTransform frame = CreateLocalFrameTransform(frameTransform!.Value, x, y);
            shape.Transform = shape.Transform.HasValue ? shape.Transform.Value.Then(frame) : frame;
        }

        if (allowOverflow) {
            var item = new OfficeDrawingShape(shape, x, y);
            _shapes.Add(item);
            _elements.Add(item);
        } else {
            AddShape(shape, x, y);
        }
    }

    /// <summary>
    /// Adds the turn and mirroring of a frame to content that may have its own. The content's box moves to where the frame
    /// takes its centre, because two turns around different points, or a mirroring undone by another, have no other shared form.
    /// </summary>
    private static void NestTurn(OfficeImageFrameTransform frame, double width, double height, ref double x, ref double y,
        ref double rotation, ref double centerX, ref double centerY, ref bool flipHorizontal, ref bool flipVertical) {
        if (rotation == 0D && !flipHorizontal && !flipVertical) {
            (rotation, centerX, centerY) = (frame.RotationDegrees, frame.CenterX, frame.CenterY);
            (flipHorizontal, flipVertical) = (frame.FlipHorizontal, frame.FlipVertical);
            return;
        }
        var own = new OfficeImageFrameTransform(rotation, centerX, centerY, flipHorizontal, flipVertical);
        OfficePoint center = own.CreateDestinationTransform().Then(frame.CreateDestinationTransform())
            .TransformPoint(new OfficePoint(x + width / 2D, y + height / 2D));
        (x, y, centerX, centerY) = (center.X - width / 2D, center.Y - height / 2D, center.X, center.Y);
        rotation = frame.RotationDegrees + (frame.FlipHorizontal != frame.FlipVertical ? -rotation : rotation);
        flipHorizontal ^= frame.FlipHorizontal;
        flipVertical ^= frame.FlipVertical;
    }

    private void AddNestedText(OfficeDrawingText text, double offsetX, double offsetY, OfficeImageFrameTransform? frameTransform, bool allowOverflow) {
        double x = offsetX + text.X;
        double y = offsetY + text.Y;
        // The turn of the frame moves the box of text that has a turn of its own, so the box is checked before.
        if (!allowOverflow && (x + text.Width > Width || y + text.Height > Height)) {
            throw new ArgumentOutOfRangeException(nameof(text), "Drawing text must fit inside the drawing bounds.");
        }
        double rotationDegrees = text.RotationDegrees;
        double rotationCenterX = text.RotationCenterX + offsetX;
        double rotationCenterY = text.RotationCenterY + offsetY;
        bool flipHorizontal = text.FlipHorizontal;
        bool flipVertical = text.FlipVertical;
        if (frameTransform.HasValue && frameTransform.Value.HasTransform) {
            OfficeImageFrameTransform frame = frameTransform.Value;
            NestTurn(frame, text.Width, text.Height, ref x, ref y, ref rotationDegrees, ref rotationCenterX, ref rotationCenterY, ref flipHorizontal, ref flipVertical);
        }

        var item = new OfficeDrawingText(
            text.Text,
            x,
            y,
            text.Width,
            text.Height,
            text.Font,
            text.Color,
            text.Alignment,
            text.LineHeight,
            text.VerticalAlignment,
            rotationDegrees,
            rotationCenterX,
            rotationCenterY,
            text.WrapText,
            text.ShrinkToFit,
            text.StackedText,
            flipHorizontal,
            flipVertical,
            text.Padding,
            text.ParagraphIndent,
            text.OverflowBehavior,
            text.TextAdvanceWidth,
            text.UnderlineStyle,
            text.StrikethroughStyle,
            text.Baseline,
            text.BaselineLevel,
            text.BaselineScale,
            text.BaselineOffset,
            text.DecorationColor,
            text.FeatureSettings,
            text.FontPalette,
            text.TextDirection);
        text.CopyPaintTo(item);
        if (text.GlyphTransform is { } glyphTransform) {
            item.GlyphTransform = OfficeTransform.Translate(-offsetX, -offsetY).Then(glyphTransform)
                .Then(OfficeTransform.Translate(offsetX, offsetY));
        }
        _elements.Add(item);
    }

    private void AddNestedRichText(OfficeDrawingRichText richText, double offsetX, double offsetY, OfficeImageFrameTransform? frameTransform, bool allowOverflow) {
        double x = offsetX + richText.X;
        double y = offsetY + richText.Y;
        // The turn of the frame moves the box of text that has a turn of its own, so the box is checked before.
        if (!allowOverflow && (x < 0D || y < 0D || x + richText.Width > Width || y + richText.Height > Height)) {
            throw new ArgumentOutOfRangeException(nameof(richText), "Drawing rich text must fit inside the drawing bounds.");
        }
        double rotationDegrees = richText.RotationDegrees;
        double rotationCenterX = richText.RotationCenterX + offsetX;
        double rotationCenterY = richText.RotationCenterY + offsetY;
        bool flipHorizontal = richText.FlipHorizontal;
        bool flipVertical = richText.FlipVertical;
        if (frameTransform.HasValue && frameTransform.Value.HasTransform) {
            OfficeImageFrameTransform frame = frameTransform.Value;
            NestTurn(frame, richText.Width, richText.Height, ref x, ref y, ref rotationDegrees, ref rotationCenterX, ref rotationCenterY, ref flipHorizontal, ref flipVertical);
        }

        var item = new OfficeDrawingRichText(
            richText.Runs,
            x,
            y,
            richText.Width,
            richText.Height,
            richText.Alignment,
            richText.LineHeight,
            richText.VerticalAlignment,
            rotationDegrees,
            rotationCenterX,
            rotationCenterY,
            richText.WrapText,
            richText.ShrinkToFit,
            flipHorizontal,
            flipVertical,
            richText.Padding,
            richText.ParagraphIndent,
            allowOverflow: true).WithParagraphs(richText.Paragraphs).WithTextAreaAlignment(richText.TextAreaAlignment);
        item.NormalizeHorizontalPaint = richText.NormalizeHorizontalPaint;
        item.NativePublisherFrame = richText.NativePublisherFrame;
        _elements.Add(item);
    }

    private void AddNestedImage(OfficeDrawingImage image, double offsetX, double offsetY, OfficeImageFrameTransform? frameTransform, bool allowOverflow) {
        OfficeImageProjection projection = image.Projection.Translate(offsetX, offsetY);
        if (frameTransform.HasValue && frameTransform.Value.HasTransform) {
            OfficeImageFrameTransform frame = frameTransform.Value;
            double x = projection.X, y = projection.Y, rotation = projection.RotationDegrees, centerX = projection.RotationCenterX, centerY = projection.RotationCenterY;
            bool flipHorizontal = projection.FlipHorizontal, flipVertical = projection.FlipVertical;
            NestTurn(frame, projection.Width, projection.Height, ref x, ref y, ref rotation, ref centerX, ref centerY, ref flipHorizontal, ref flipVertical);
            projection = new OfficeImageProjection(new OfficeImagePlacement(x, y, projection.Width, projection.Height), projection.SourceCrop,
                rotation, centerX, centerY, flipHorizontal, flipVertical);
        }

        if (allowOverflow) {
            var item = image.WithProjection(projection);
            _images.Add(item);
            _elements.Add(item);
        } else {
            AddImageCore(image.EncodedBytes, image.ContentType, projection, image.AltText, image.Opacity, image.Interpolate,
                allowOverflow: false, useDataSnapshot: false, image.AltTextTitle, image.Decorative, image.IsSoftMasked);
        }
    }

    private void AddNestedGroup(OfficeDrawingGroup group, double offsetX, double offsetY, OfficeImageFrameTransform? frameTransform, bool allowOverflow) {
        OfficeImageFrameTransform? groupTransform = group.FrameTransform;
        if (groupTransform.HasValue && groupTransform.Value.HasTransform && frameTransform.HasValue && frameTransform.Value.HasTransform) {
            double wrapperWidth = group.X + group.ClipPath.Width;
            double wrapperHeight = group.Y + group.ClipPath.Height;
            var wrapper = new OfficeDrawing(wrapperWidth, wrapperHeight);
            if (group.ActualText == null) {
                wrapper.AddClippedDrawing(group.InnerDrawing, group.X, group.Y, group.ClipPath, group.ContentOffsetX, group.ContentOffsetY, groupTransform.Value);
            } else {
                wrapper.Fonts.AddRange(group.InnerDrawing.Fonts);
                wrapper._elements.Add(new OfficeDrawingGroup(
                    group.InnerDrawing,
                    group.X,
                    group.Y,
                    group.ClipPath,
                    group.ContentOffsetX,
                    group.ContentOffsetY,
                    groupTransform.Value,
                    group.ActualText,
                    group.ActualTextAnchorX,
                    group.ActualTextAnchorY));
            }
            ((OfficeDrawingGroup)wrapper._elements[wrapper._elements.Count - 1]).UnfilteredGeometryBounds = group.UnfilteredGeometryBounds;
            AddNestedGroupElement(wrapper, offsetX, offsetY, OfficeClipPath.Rectangle(wrapperWidth, wrapperHeight), 0D, 0D, frameTransform.Value, allowOverflow);
            return;
        }

        if ((!groupTransform.HasValue || !groupTransform.Value.HasTransform) && frameTransform.HasValue && frameTransform.Value.HasTransform) {
            groupTransform = frameTransform;
        } else if (groupTransform.HasValue && groupTransform.Value.HasTransform) {
            // An existing child's destination-space center moves with its translated frame.
            OfficeImageFrameTransform original = groupTransform.Value;
            groupTransform = new OfficeImageFrameTransform(original.RotationDegrees,
                original.CenterX + offsetX, original.CenterY + offsetY, original.FlipHorizontal, original.FlipVertical);
        }

        if (SharesNestedContent || group.SharesContent) {
            _elements.Add(group.ShareAt(offsetX, offsetY, groupTransform));
        } else if (groupTransform.HasValue) {
            AddNestedGroupElement(group.InnerDrawing, offsetX + group.X, offsetY + group.Y, group.ClipPath, group.ContentOffsetX, group.ContentOffsetY, groupTransform.Value, allowOverflow, group.ActualText, offsetX + group.ActualTextAnchorX, offsetY + group.ActualTextAnchorY, group.UnfilteredGeometryBounds);
        } else {
            AddNestedGroupElement(group.InnerDrawing, offsetX + group.X, offsetY + group.Y, group.ClipPath, group.ContentOffsetX, group.ContentOffsetY, null, allowOverflow, group.ActualText, offsetX + group.ActualTextAnchorX, offsetY + group.ActualTextAnchorY, group.UnfilteredGeometryBounds);
        }
    }

    private void AddNestedGroupElement(OfficeDrawing drawing, double x, double y, OfficeClipPath clipPath, double contentOffsetX, double contentOffsetY, OfficeImageFrameTransform? frameTransform, bool allowOverflow, string? actualText = null, double actualTextAnchorX = 0D, double actualTextAnchorY = 0D, (double Left, double Top, double Right, double Bottom)? unfilteredGeometryBounds = null) {
        if (actualText != null) {
            _elements.Add(new OfficeDrawingGroup(drawing, x, y, clipPath, contentOffsetX, contentOffsetY, frameTransform, actualText, actualTextAnchorX, actualTextAnchorY) { UnfilteredGeometryBounds = unfilteredGeometryBounds });
            return;
        }
        if (allowOverflow) {
            _elements.Add(new OfficeDrawingGroup(drawing, x, y, clipPath, contentOffsetX, contentOffsetY, frameTransform));
        } else if (frameTransform.HasValue) {
            AddClippedDrawing(drawing, x, y, clipPath, contentOffsetX, contentOffsetY, frameTransform.Value);
        } else {
            AddClippedDrawing(drawing, x, y, clipPath, contentOffsetX, contentOffsetY);
        }
        ((OfficeDrawingGroup)_elements[_elements.Count - 1]).UnfilteredGeometryBounds = unfilteredGeometryBounds;
    }

    private static OfficeTransform CreateLocalFrameTransform(OfficeImageFrameTransform frameTransform, double elementX, double elementY) {
        return OfficeTransform.Translate(elementX, elementY)
            .Then(frameTransform.CreateDestinationTransform())
            .Then(OfficeTransform.Translate(-elementX, -elementY));
    }

    private int GetBehindContentInsertIndex() {
        if (_elements.Count == 0) {
            return 0;
        }

        int index = 0;
        if (_elements[0] is OfficeDrawingShape shape &&
            shape.X == 0D &&
            shape.Y == 0D &&
            shape.Shape.Kind == OfficeShapeKind.Rectangle &&
            shape.Shape.Width == Width &&
            shape.Shape.Height == Height &&
            shape.Shape.StrokeWidth <= 0D) {
            index = 1;
        }

        while (index < _elements.Count && _behindContentElements.Contains(_elements[index])) {
            index++;
        }

        return index;
    }

    private int AddBehindContentElement(OfficeDrawingElement item) {
        _behindContentElements.Add(item);
        if (_behindContentBatchDepth > 0) {
            _elements.Add(item);
            return _elements.Count - 1;
        }

        int index = GetBehindContentInsertIndex();
        _elements.Insert(index, item);
        return index;
    }

    /// <summary>Puts a clipped nested group between the elements that are already there.</summary>
    internal void InsertClippedDrawing(int index, OfficeDrawing drawing, double x, double y, OfficeClipPath clipPath, double contentOffsetX, double contentOffsetY) {
        AddClippedDrawingForRendering(drawing, x, y, clipPath, contentOffsetX, contentOffsetY);
        OfficeDrawingElement group = _elements[_elements.Count - 1];
        _elements.RemoveAt(_elements.Count - 1);
        _elements.Insert(index, group);
    }

    /// <summary>Inserts shapes that may reach beyond this drawing at a place in the paint order.</summary>
    internal void InsertShapes(int index, IReadOnlyList<OfficeDrawingShape> shapes) {
        _shapes.InsertRange(GetTypedElementInsertIndex<OfficeDrawingShape>(index), shapes);
        _elements.InsertRange(index, shapes);
    }

    internal void RemoveShapes(Predicate<OfficeShape> match) {
        _shapes.RemoveAll(item => match(item.Shape));
        _elements.RemoveAll(item => item is OfficeDrawingShape shape && match(shape.Shape));
    }

    /// <summary>
    /// Defers behind-content ordering so importers can add many background elements in linear time.
    /// Paint order is restored when the returned scope is disposed.
    /// </summary>
    internal IDisposable DeferBehindContentOrdering() {
        _behindContentBatchDepth++;
        return new BehindContentOrderingScope(this);
    }

    private void EndBehindContentOrdering() {
        if (_behindContentBatchDepth <= 0) return;
        _behindContentBatchDepth--;
        if (_behindContentBatchDepth != 0) return;

        int backgroundIndex = GetPageBackgroundIndex();
        var ordered = new List<OfficeDrawingElement>(_elements.Count);
        if (backgroundIndex >= 0) ordered.Add(_elements[backgroundIndex]);
        for (int index = 0; index < _elements.Count; index++) {
            if (index != backgroundIndex && _behindContentElements.Contains(_elements[index])) {
                ordered.Add(_elements[index]);
            }
        }
        for (int index = 0; index < _elements.Count; index++) {
            if (index != backgroundIndex && !_behindContentElements.Contains(_elements[index])) {
                ordered.Add(_elements[index]);
            }
        }

        _elements.Clear();
        _elements.AddRange(ordered);
        _shapes.Clear();
        _images.Clear();
        for (int index = 0; index < _elements.Count; index++) {
            if (_elements[index] is OfficeDrawingShape shape) _shapes.Add(shape);
            if (_elements[index] is OfficeDrawingImage image) _images.Add(image);
        }
    }

    private int GetPageBackgroundIndex() {
        if (_elements.Count == 0) return -1;
        return _elements[0] is OfficeDrawingShape shape
            && shape.X == 0D
            && shape.Y == 0D
            && shape.Shape.Kind == OfficeShapeKind.Rectangle
            && shape.Shape.Width == Width
            && shape.Shape.Height == Height
            && shape.Shape.StrokeWidth <= 0D
            ? 0
            : -1;
    }

    private sealed class BehindContentOrderingScope : IDisposable {
        private OfficeDrawing? _owner;

        internal BehindContentOrderingScope(OfficeDrawing owner) {
            _owner = owner;
        }

        public void Dispose() {
            OfficeDrawing? owner = _owner;
            _owner = null;
            owner?.EndBehindContentOrdering();
        }
    }

    private int GetTypedElementInsertIndex<T>(int elementIndex) where T : OfficeDrawingElement {
        int index = 0;
        for (int i = 0; i < elementIndex; i++) {
            if (_elements[i] is T) {
                index++;
            }
        }

        return index;
    }

    /// <summary>Creates a detached copy of this drawing and all positioned elements.</summary>
    public OfficeDrawing Clone() {
        var clone = new OfficeDrawing(Width, Height) { _fonts = CloneFonts(), TextShapingProvider = TextShapingProvider, TextShapingLanguage = TextShapingLanguage, SvgTextAsPaths = SvgTextAsPaths };
        clone.PostCompositionColorTransform = PostCompositionColorTransform;
        clone.CompositesOverBackdrop = CompositesOverBackdrop;
        clone.KnocksOutEarlierElements = KnocksOutEarlierElements;
        for (int i = 0; i < _elements.Count; i++) {
            OfficeDrawingElement element = _elements[i].CloneElement();
            element.SourceElementIds = _elements[i].SourceElementIds;
            element.SourcePaintOrder = _elements[i].SourcePaintOrder;
            element.SourceTextKey = _elements[i].SourceTextKey;
            clone._elements.Add(element);
            if (_behindContentElements.Contains(_elements[i])) {
                clone._behindContentElements.Add(element);
            }

            if (element is OfficeDrawingShape shape) {
                clone._shapes.Add(shape);
            } else if (element is OfficeDrawingImage image) {
                clone._images.Add(image);
            } else if (element is OfficeDrawingImagePattern imagePattern) {
                clone._imagePatterns.Add(imagePattern);
            }
        }

        return clone;
    }

    private static bool ContainsImagePattern(OfficeDrawing drawing) {
        for (int index = 0; index < drawing.Elements.Count; index++) {
            if (drawing.Elements[index] is OfficeDrawingImagePattern) return true;
            if (drawing.Elements[index] is OfficeDrawingGroup group && ContainsImagePattern(group.InnerDrawing)) return true;
            if (drawing.Elements[index] is OfficeDrawingEffectGroup effectGroup && ContainsImagePattern(effectGroup.InnerDrawing)) return true;
        }

        return false;
    }

    private static void ValidatePositiveFinite(double value, string paramName) {
        if (double.IsNaN(value) || double.IsInfinity(value) || value <= 0) {
            throw new ArgumentOutOfRangeException(paramName, "Drawing dimensions must be finite positive numbers.");
        }
    }

    // A clip cut to the drawing can end a rounding error outside it once its path is measured again.
    private static bool EndsBeyond(double start, double length, double limit) =>
        start + length - limit > Math.Max(1D, limit) * 1E-9D;

    private static void ValidateFiniteNonNegative(double value, string paramName) {
        if (double.IsNaN(value) || double.IsInfinity(value) || value < 0) {
            throw new ArgumentOutOfRangeException(paramName, "Drawing coordinates must be finite non-negative numbers.");
        }
    }

    private static void ValidateFinite(double value, string paramName) {
        if (double.IsNaN(value) || double.IsInfinity(value)) {
            throw new ArgumentOutOfRangeException(paramName, "Drawing coordinates must be finite numbers.");
        }
    }
}
