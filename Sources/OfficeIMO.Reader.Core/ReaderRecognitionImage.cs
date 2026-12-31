using System.Globalization;
using OfficeIMO.Drawing;

namespace OfficeIMO.Reader;

/// <summary>
/// The picture that text recognition gets when it is not the stored image itself: the part that a document shows, or a
/// photo turned upright, or a picture in a format that the engine accepts.
/// </summary>
internal sealed class ReaderRecognitionImage {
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

    /// <summary>
    /// Reads the edges of an <c>a:srcRect</c>: thousandths of a percent or, in Strict files, a percentage such as <c>50%</c>.
    /// </summary>
    internal static OfficeImageSourceCrop ReadCrop(string? left, string? top, string? right, string? bottom) {
        return ReadVisiblePart(Read(left), Read(top), Read(right), Read(bottom));

        static double Read(string? edge) {
            string text = edge?.Trim() ?? string.Empty;
            bool isPercentage = text.EndsWith("%", StringComparison.Ordinal);
            if (isPercentage) text = text.Substring(0, text.Length - 1);
            return double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out double value) ? value / (isPercentage ? 100D : 100000D) : 0D;
        }
    }

    /// <summary>
    /// Reads which part of a picture a document shows from the shares that its edges hide. Negative shares add space and hide
    /// nothing. The result has no visible area when the edges hide the whole picture.
    /// </summary>
    internal static OfficeImageSourceCrop ReadVisiblePart(double left, double top, double right, double bottom) =>
        Math.Max(left, 0D) + Math.Max(right, 0D) >= 1D || Math.Max(top, 0D) + Math.Max(bottom, 0D) >= 1D
            ? NothingVisible : OfficeImageSourceCrop.FromClampedFractions(left, top, right, bottom);

    /// <summary>The crop of a picture of which no part is known to be visible.</summary>
    internal static OfficeImageSourceCrop NothingVisible { get; } = OfficeImageSourceCrop.FromClampedFractions(1D, 1D, 1D, 1D);

    /// <summary>Whether a crop hides pixels of a picture. Files can state edges of a fraction of a pixel, which hide nothing.</summary>
    internal static bool HidesPixels(OfficeImageSourceCrop crop, int? width, int? height) {
        if (!crop.HasCrop) return false;
        return Hides(crop.Left, width) || Hides(crop.Right, width) || Hides(crop.Top, height) || Hides(crop.Bottom, height);

        static bool Hides(double share, int? size) => size > 0 ? Math.Round(share * size.Value) > 0D : share > 0D;
    }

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

    /// <summary>Reads how the camera that made a JPEG or PNG picture recorded that it is seen.</summary>
    internal static OfficeImageOrientation ReadRecordedOrientation(byte[] payload, CancellationToken cancellationToken) {
        if (IsJpeg(payload)) {
            return OfficeRasterImage.TryInspect(payload, out OfficeRasterContainerInfo? info, cancellationToken: cancellationToken) && info!.Frames.Count > 0
                ? info.Frames[0].Orientation : OfficeImageOrientation.Normal;
        }
        if (!IsPng(payload)) return OfficeImageOrientation.Normal;
        try {
            return OfficeImageMetadata.Read(payload, cancellationToken).GetExifValue(OfficeExifTag.Orientation)?.Value is ushort value and >= 1 and <= 8
                ? (OfficeImageOrientation)value : OfficeImageOrientation.Normal;
        } catch (FormatException) {
            return OfficeImageOrientation.Normal;
        }
    }

    private static bool IsJpeg(byte[] payload) => payload.Length > 2 && payload[0] == 0xFF && payload[1] == 0xD8;

    private static bool IsPng(byte[] payload) => payload.Length > 8 && payload[0] == 0x89 && payload[1] == (byte)'P' && payload[2] == (byte)'N' && payload[3] == (byte)'G';

    /// <summary>
    /// Turns a picture as it is seen, in the format given or else in JPEG for a JPEG and in PNG for the others. Returns null
    /// when that changes nothing or the picture cannot be decoded.
    /// </summary>
    internal static ReaderRecognitionImage? TryPrepare(byte[] payload, OfficeImageOrientation orientation, OfficeImageExportFormat? format, CancellationToken cancellationToken) {
        if (orientation == OfficeImageOrientation.Normal && format is null || Decode(payload, cancellationToken) is not OfficeRasterImage image) return null;
        try {
            return new ReaderRecognitionImage(orientation == OfficeImageOrientation.Normal ? image : image.Orient(orientation, cancellationToken),
                format ?? (IsJpeg(payload) ? OfficeImageExportFormat.Jpeg : OfficeImageExportFormat.Png),
                0, 0, image.Width, image.Height, orientation, cancellationToken);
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
