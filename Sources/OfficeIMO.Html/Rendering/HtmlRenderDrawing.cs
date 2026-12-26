using OfficeIMO.Drawing;

namespace OfficeIMO.Html;

/// <summary>Positioned shared vector drawing emitted by HTML layout.</summary>
public sealed class HtmlRenderDrawing : HtmlRenderVisual {
    private readonly OfficeDrawing _drawing;
    private readonly HtmlRenderImageData? _imageData;
    private readonly double? _imageX;
    private readonly double? _imageY;
    private readonly double? _imageWidth;
    private readonly double? _imageHeight;

    internal HtmlRenderDrawing(
        OfficeDrawing drawing,
        double x,
        double y,
        double width,
        double height,
        int paintOrder,
        string? altText,
        string? linkUri,
        string? source,
        double? layoutY = null,
        byte[]? imageBytes = null,
        string? imageContentType = null,
        OfficeImageSourceCrop sourceCrop = default,
        double? imageX = null,
        double? imageY = null,
        double? imageWidth = null,
        double? imageHeight = null)
        : base(HtmlRenderVisualKind.Drawing, x, y, width, height, paintOrder, linkUri, source, layoutY) {
        _drawing = (drawing ?? throw new ArgumentNullException(nameof(drawing))).Clone();
        _imageData = imageBytes is { Length: > 0 } ? new HtmlRenderImageData(imageBytes) : null;
        ImageContentType = imageContentType;
        SourceCrop = sourceCrop;
        _imageX = imageX;
        _imageY = imageY;
        _imageWidth = imageWidth;
        _imageHeight = imageHeight;
        AltText = altText;
    }

    private HtmlRenderDrawing(
        OfficeDrawing drawing,
        double x,
        double y,
        double width,
        double height,
        int paintOrder,
        string? altText,
        string? linkUri,
        string? source,
        double layoutY,
        bool clone,
        HtmlRenderImageData? imageData,
        string? imageContentType,
        OfficeImageSourceCrop sourceCrop,
        double? imageX,
        double? imageY,
        double? imageWidth,
        double? imageHeight)
        : base(HtmlRenderVisualKind.Drawing, x, y, width, height, paintOrder, linkUri, source, layoutY) {
        _drawing = clone ? drawing.Clone() : drawing;
        _imageData = imageData;
        ImageContentType = imageContentType;
        SourceCrop = sourceCrop;
        _imageX = imageX;
        _imageY = imageY;
        _imageWidth = imageWidth;
        _imageHeight = imageHeight;
        AltText = altText;
    }

    /// <summary>Detached snapshot of the vector scene.</summary>
    public OfficeDrawing Drawing => _drawing.Clone();

    /// <summary>Optional alternative text inherited from the source image.</summary>
    public string? AltText { get; }

    internal byte[]? ImageBytes => _imageData?.EncodedBytes;

    internal string? ImageContentType { get; }

    internal OfficeImageSourceCrop SourceCrop { get; }

    internal double ImageX => _imageX ?? X;

    internal double ImageY => _imageY ?? Y;

    internal double ImageWidth => _imageWidth ?? Width;

    internal double ImageHeight => _imageHeight ?? Height;

    /// <summary>
    /// Whether blend modes inside the drawing composite with the page underneath, as inline SVG does.
    /// An SVG used as an image is its own isolated surface.
    /// </summary>
    internal bool BlendsWithBackdrop { get; init; }

    internal static HtmlRenderDrawing CreateShared(
        OfficeDrawing drawing,
        double x,
        double y,
        double width,
        double height,
        int paintOrder,
        string? altText,
        string? linkUri,
        string? source) =>
        new HtmlRenderDrawing(drawing, x, y, width, height, paintOrder, altText, linkUri, source, y,
            clone: false, imageData: null, imageContentType: null, sourceCrop: default,
            imageX: null, imageY: null, imageWidth: null, imageHeight: null);

    internal OfficeDrawing InnerDrawing => _drawing;

    /// <summary>Maps the painted colours. The encoded source stays for documents that embed the picture itself.</summary>
    internal HtmlRenderDrawing MapColors(Func<OfficeColor, OfficeColor> color, Func<byte[], byte[]?> image) =>
        CopyStackingContextTo(new HtmlRenderDrawing(_drawing.MapColors(color, image), X, Y, Width, Height, PaintOrder, AltText, LinkUri, Source, LayoutY,
            clone: false, _imageData, ImageContentType, SourceCrop, _imageX, _imageY, _imageWidth, _imageHeight) {
            BlendsWithBackdrop = BlendsWithBackdrop
        });

    internal HtmlRenderDrawing WithRenamedFonts(Func<string, string> renameFace, Func<string, string> renameRequest,
        CancellationToken cancellationToken) {
        OfficeDrawing renamed = _drawing.Clone();
        renamed.RenameFonts(renameFace, renameRequest, cancellationToken);
        return CopyStackingContextTo(new HtmlRenderDrawing(renamed, X, Y, Width, Height, PaintOrder, AltText,
            LinkUri, Source, LayoutY, clone: false, _imageData, ImageContentType, SourceCrop,
            _imageX, _imageY, _imageWidth, _imageHeight) { BlendsWithBackdrop = BlendsWithBackdrop });
    }

    internal override HtmlRenderVisual TranslateCore(double offsetX, double offsetY, int paintOrder) =>
        new HtmlRenderDrawing(_drawing, X + offsetX, Y + offsetY, Width, Height, paintOrder, AltText,
            LinkUri, Source, LayoutY + offsetY, clone: false, _imageData, ImageContentType, SourceCrop,
            _imageX + offsetX, _imageY + offsetY, _imageWidth, _imageHeight) { BlendsWithBackdrop = BlendsWithBackdrop };

    internal override HtmlRenderVisual TranslatePaintCore(double offsetX, double offsetY, int paintOrder) =>
        new HtmlRenderDrawing(_drawing, X + offsetX, Y + offsetY, Width, Height, paintOrder, AltText,
            LinkUri, Source, LayoutY, clone: false, _imageData, ImageContentType, SourceCrop,
            _imageX + offsetX, _imageY + offsetY, _imageWidth, _imageHeight) { BlendsWithBackdrop = BlendsWithBackdrop };
}