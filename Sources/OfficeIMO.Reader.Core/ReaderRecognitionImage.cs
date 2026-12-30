using OfficeIMO.Drawing;

namespace OfficeIMO.Reader;

/// <summary>
/// The picture that text recognition gets when it is not the stored image itself: the part that a document shows, or a
/// photo turned upright.
/// </summary>
internal sealed class ReaderRecognitionImage {
    /// <summary>Edges thinner than this share of the picture hold no readable text.</summary>
    private const double MinimumShare = 0.005D;

    private readonly int _left;
    private readonly int _top;
    private readonly int _sourceWidth;
    private readonly int _sourceHeight;
    private readonly OfficeImageOrientation _orientation;

    private ReaderRecognitionImage(OfficeRasterImage image, OfficeImageExportFormat format, int left, int top, int sourceWidth, int sourceHeight,
        OfficeImageOrientation orientation, CancellationToken cancellationToken) {
        Payload = image.ToBytes(format, cancellationToken: cancellationToken);
        (MediaType, Extension) = format == OfficeImageExportFormat.Jpeg ? ("image/jpeg", ".jpg") : ("image/png", ".png");
        (Width, Height, _left, _top, _sourceWidth, _sourceHeight, _orientation) = (image.Width, image.Height, left, top, sourceWidth, sourceHeight, orientation);
    }

    internal byte[] Payload { get; }
    internal string MediaType { get; }
    internal string Extension { get; }
    internal int Width { get; }
    internal int Height { get; }

    /// <summary>Reads the edges of an <c>a:srcRect</c>, in thousandths of a percent. Negative values add space and hide nothing.</summary>
    internal static OfficeImageSourceCrop ReadCrop(int? left, int? top, int? right, int? bottom) =>
        OfficeImageSourceCrop.FromClampedFractions((left ?? 0) / 100000D, (top ?? 0) / 100000D, (right ?? 0) / 100000D, (bottom ?? 0) / 100000D);

    internal static bool HidesContent(OfficeImageSourceCrop crop) =>
        crop.Left >= MinimumShare || crop.Top >= MinimumShare || crop.Right >= MinimumShare || crop.Bottom >= MinimumShare;

    /// <summary>Cuts out the visible part of a picture, or returns null when the picture cannot be decoded or shows nothing.</summary>
    internal static ReaderRecognitionImage? TryCrop(byte[] payload, OfficeImageSourceCrop crop, CancellationToken cancellationToken) {
        // The crop counts from the edges of the stored pixels.
        if (!crop.HasVisibleSourceArea || Decode(payload, cancellationToken) is not OfficeRasterImage image) return null;
        int left = (int)Math.Round(crop.Left * image.Width), top = (int)Math.Round(crop.Top * image.Height);
        int width = (int)Math.Round((1D - crop.Right) * image.Width) - left, height = (int)Math.Round((1D - crop.Bottom) * image.Height) - top;
        if (width <= 0 || height <= 0) return null;
        try {
            return new ReaderRecognitionImage(image.Crop(left, top, width, height, cancellationToken), OfficeImageExportFormat.Png, left, top,
                image.Width, image.Height, OfficeImageOrientation.Normal, cancellationToken);
        } catch (ArgumentException) {
            // The pixels and their copy exceed the limit for decoded pictures.
            return null;
        }
    }

    /// <summary>Turns a photo as its camera recorded, or returns null when it is upright already or cannot be decoded.</summary>
    internal static ReaderRecognitionImage? TryTurnUpright(byte[] payload, CancellationToken cancellationToken) {
        if (payload.Length < 2 || payload[0] != 0xFF || payload[1] != 0xD8 ||
            !OfficeRasterImage.TryInspect(payload, out OfficeRasterContainerInfo? info, cancellationToken: cancellationToken) ||
            info!.Frames.Count == 0 || info.Frames[0].Orientation is OfficeImageOrientation.Normal ||
            Decode(payload, cancellationToken) is not OfficeRasterImage image) return null;
        OfficeImageOrientation orientation = info.Frames[0].Orientation;
        try {
            return new ReaderRecognitionImage(image.Orient(orientation, cancellationToken), OfficeImageExportFormat.Jpeg, 0, 0,
                image.Width, image.Height, orientation, cancellationToken);
        } catch (ArgumentException) {
            return null;
        }
    }

    /// <summary>Translates a rectangle of this picture into the stored image, in pixels or in shares of the size.</summary>
    internal (double X, double Y, double Width, double Height) ToSource(double x, double y, double width, double height, bool normalized) {
        if (normalized) (x, y, width, height) = (x * Width, y * Height, width * Width, height * Height);
        double right = Width - x - width, bottom = Height - y - height;
        (x, y) = (int)_orientation switch {
            2 => (right, y),
            3 => (right, bottom),
            4 => (x, bottom),
            5 => (y, x),
            6 => (y, right),
            7 => (bottom, right),
            8 => (bottom, x),
            _ => (x + _left, y + _top)
        };
        if ((int)_orientation >= 5) (width, height) = (height, width);
        return normalized ? (x / _sourceWidth, y / _sourceHeight, width / _sourceWidth, height / _sourceHeight) : (x, y, width, height);
    }

    private static OfficeRasterImage? Decode(byte[] payload, CancellationToken cancellationToken) =>
        OfficeRasterImage.TryLoad(payload, out OfficeRasterImage? image, new OfficeRasterDecodeOptions { ApplyExifOrientation = false }, cancellationToken) ? image : null;
}
