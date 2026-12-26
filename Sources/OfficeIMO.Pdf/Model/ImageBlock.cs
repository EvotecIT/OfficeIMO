using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal sealed class ImageBlock : IPdfBlock {
    private byte[]? _data;
    /// <summary>The encoded image. A drawing is encoded only when something asks for its bytes; the writer paints the drawing itself.</summary>
    public byte[] Data => _data ??= OfficeDrawingSvgExporter.ToSvgBytes(SvgDrawing!);
    public double Width { get; }
    public double Height { get; }
    public OfficeImageInfo Info { get; }
    public PdfWriter.PdfImageStream? PreparedStream { get; }
    /// <summary>The parsed drawing of an SVG image drawn as vectors; <c>null</c> for raster images.</summary>
    public OfficeDrawing? SvgDrawing { get; }
    public PdfImageStyle? Style { get; }
    /// <summary>Whether Start and End in the style, or in the page default when there is none, count from the right.</summary>
    public bool IsRightToLeft { get; set; }
    public string? LinkUri { get; }
    public string? LinkContents { get; }
    public OfficeAlignment Alignment => (Style ?? new PdfImageStyle()).Alignment;
    public OfficeClipPath? ClipPath => Style?.ClipPath;
    public OfficeImageFit Fit => (Style ?? new PdfImageStyle()).Fit;
    public string? AltText => Style?.AltText;

    /// <summary>Creates a block for a drawing that has no encoded image of its own.</summary>
    public ImageBlock(OfficeDrawing drawing, double width, double height, OfficeImageInfo info, PdfImageStyle style)
        : this(null, width, height, info, style, null, null, null, drawing) =>
        Guard.NotNull(drawing, nameof(drawing));

    public ImageBlock(byte[] data, double width, double height, OfficeImageInfo info, PdfImageStyle? style = null, string? linkUri = null, string? linkContents = null, bool useDataSnapshot = false, PdfWriter.PdfImageStream? preparedStream = null, OfficeDrawing? svgDrawing = null)
        : this(CheckData(data, useDataSnapshot), width, height, info, style, linkUri, linkContents, preparedStream, svgDrawing) {
    }

    private static byte[] CheckData(byte[] data, bool useDataSnapshot) {
        Guard.NotNullOrEmpty(data, nameof(data));
        return useDataSnapshot ? data : (byte[])data.Clone();
    }

    private ImageBlock(byte[]? data, double width, double height, OfficeImageInfo info, PdfImageStyle? style, string? linkUri, string? linkContents,
        PdfWriter.PdfImageStream? preparedStream, OfficeDrawing? svgDrawing) {
        Guard.Positive(width, nameof(width));
        Guard.Positive(height, nameof(height));
        Guard.NotNull(info, nameof(info));
        Guard.OptionalUriAction(linkUri, nameof(linkUri));
        if (linkContents != null && linkUri == null) {
            throw new ArgumentException("Image link contents require a link URI.", nameof(linkContents));
        }

        if (linkContents != null) {
            Guard.NotNullOrWhiteSpace(linkContents, nameof(linkContents));
        }

        _data = data;
        Width = width;
        Height = height;
        Info = info;
        PreparedStream = preparedStream;
        SvgDrawing = svgDrawing;
        Style = style?.Clone();
        LinkUri = linkUri;
        LinkContents = linkUri == null ? null : linkContents ?? "Image";
    }

    public ImageBlock(byte[] data, double width, double height, OfficeAlignment alignment, OfficeImageInfo info, OfficeClipPath? clipPath = null, OfficeImageFit fit = OfficeImageFit.Stretch, string? linkUri = null, string? linkContents = null)
        : this(data, width, height, info, new PdfImageStyle {
            Alignment = alignment,
            ClipPath = clipPath,
            Fit = fit
        }, linkUri, linkContents) {
    }
}

