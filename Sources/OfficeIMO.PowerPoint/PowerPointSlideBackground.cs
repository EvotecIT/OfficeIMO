using OfficeIMO.Drawing;

namespace OfficeIMO.PowerPoint {
    /// <summary>
    /// Describes the kind of background fill currently assigned to a PowerPoint slide.
    /// </summary>
    public enum PowerPointSlideBackgroundKind {
        /// <summary>No visible background fill is resolved, including an explicit no-fill override.</summary>
        None,

        /// <summary>The slide background uses a solid RGB or RGBA color.</summary>
        SolidColor,

        /// <summary>The slide background uses an embedded image.</summary>
        Image,

        /// <summary>The slide background uses a two-stop linear RGB or RGBA gradient.</summary>
        LinearGradient,

        /// <summary>The slide background uses an Office fill that is not yet exposed as reusable data.</summary>
        Unsupported
    }

    /// <summary>
    /// Immutable snapshot of a PowerPoint slide background for exporters such as PDF.
    /// </summary>
    public sealed class PowerPointSlideBackground {
        private readonly byte[]? _imageBytes;

        private PowerPointSlideBackground(
            PowerPointSlideBackgroundKind kind,
            OfficeColor? color,
            byte[]? imageBytes,
            string? imageContentType,
            OfficeImageSourceCrop imageCrop,
            OfficeColor? gradientStartColor,
            OfficeColor? gradientEndColor,
            double? gradientAngleDegrees,
            string? unsupportedReason) {
            Kind = kind;
            Color = color;
            _imageBytes = imageBytes == null ? null : (byte[])imageBytes.Clone();
            ImageContentType = imageContentType;
            ImageCrop = imageCrop;
            GradientStartColor = gradientStartColor;
            GradientEndColor = gradientEndColor;
            GradientAngleDegrees = gradientAngleDegrees;
            UnsupportedReason = unsupportedReason;
        }

        /// <summary>Background kind.</summary>
        public PowerPointSlideBackgroundKind Kind { get; }

        /// <summary>Solid background color when <see cref="Kind"/> is <see cref="PowerPointSlideBackgroundKind.SolidColor"/>.</summary>
        public OfficeColor? Color { get; }

        /// <summary>Returns a copy of the embedded background image, or null when <see cref="Kind"/> is not <see cref="PowerPointSlideBackgroundKind.Image"/>.</summary>
        public byte[]? ToBytes() => _imageBytes == null ? null : (byte[])_imageBytes.Clone();

        /// <summary>Opens the embedded background image for reading, or returns null when <see cref="Kind"/> is not <see cref="PowerPointSlideBackgroundKind.Image"/>.</summary>
        public Stream? OpenRead() => _imageBytes == null ? null : new MemoryStream(_imageBytes, writable: false);

        /// <summary>Size of the stored picture, which the limits of an export count, also when the export shows it in other colors.</summary>
        internal int ImageByteLength { get; private set; }

        /// <summary>Whether the picture has colors that the slide changes in a way an export cannot show.</summary>
        internal bool KeepsStoredColors { get; private set; }

        /// <summary>The repeated picture of a tiled background, which <see cref="Kind"/> reports as unsupported.</summary>
        internal PowerPointBackgroundTiles? Tiles { get; private set; }

        internal static PowerPointSlideBackground Tiled(PowerPointBackgroundTiles tiles, string reason, int storedLength, bool keepsStoredColors) {
            PowerPointSlideBackground background = Unsupported(reason);
            background.Tiles = tiles;
            background.ImageByteLength = storedLength;
            background.KeepsStoredColors = keepsStoredColors;
            return background;
        }

        /// <summary>Embedded image content type when <see cref="Kind"/> is <see cref="PowerPointSlideBackgroundKind.Image"/>.</summary>
        public string? ImageContentType { get; }

        /// <summary>Source crop of the embedded background image, as fractions trimmed from each edge.</summary>
        public OfficeImageSourceCrop ImageCrop { get; }

        /// <summary>First linear gradient color when <see cref="Kind"/> is <see cref="PowerPointSlideBackgroundKind.LinearGradient"/>.</summary>
        public OfficeColor? GradientStartColor { get; }

        /// <summary>Last linear gradient color when <see cref="Kind"/> is <see cref="PowerPointSlideBackgroundKind.LinearGradient"/>.</summary>
        public OfficeColor? GradientEndColor { get; }

        /// <summary>The stops that show the gradient in an export, also those between its first and last color.</summary>
        private IReadOnlyList<OfficeGradientStop>? GradientStops { get; set; }

        private bool GradientIsScaled { get; set; }

        /// <summary>The gradient as PowerPoint shows it on a slide of this size.</summary>
        internal OfficeLinearGradient? CreateGradient(double width, double height) => GradientStops == null
            ? null : OfficeLinearGradient.FromOfficeAngle(GradientStops, GradientAngleDegrees ?? 0D, GradientIsScaled, width, height);

        /// <summary>PowerPoint linear gradient angle in degrees when available.</summary>
        public double? GradientAngleDegrees { get; }

        /// <summary>Explanation for unsupported background fills.</summary>
        public string? UnsupportedReason { get; }

        internal static PowerPointSlideBackground None() =>
            new PowerPointSlideBackground(PowerPointSlideBackgroundKind.None, null, null, null, OfficeImageSourceCrop.None, null, null, null, null);

        internal static PowerPointSlideBackground SolidColor(OfficeColor color) =>
            new PowerPointSlideBackground(PowerPointSlideBackgroundKind.SolidColor, color, null, null, OfficeImageSourceCrop.None, null, null, null, null);

        internal static PowerPointSlideBackground Image(byte[] imageBytes, string? contentType, OfficeImageSourceCrop imageCrop, int storedLength, bool keepsStoredColors) =>
            new PowerPointSlideBackground(PowerPointSlideBackgroundKind.Image, null, imageBytes, contentType, imageCrop, null, null, null, null) { ImageByteLength = storedLength, KeepsStoredColors = keepsStoredColors };

        internal static PowerPointSlideBackground LinearGradient(OfficeColor startColor, OfficeColor endColor, double angleDegrees, IReadOnlyList<OfficeGradientStop> stops, bool scaled) =>
            new PowerPointSlideBackground(PowerPointSlideBackgroundKind.LinearGradient, null, null, null, OfficeImageSourceCrop.None, startColor, endColor, angleDegrees, null) { GradientStops = stops, GradientIsScaled = scaled };

        internal static PowerPointSlideBackground Unsupported(string reason) =>
            new PowerPointSlideBackground(PowerPointSlideBackgroundKind.Unsupported, null, null, null, OfficeImageSourceCrop.None, null, null, null, reason);
    }

    /// <summary>A picture repeated over the slide, with the size of one tile in points and where the first one sits.</summary>
    internal sealed class PowerPointBackgroundTiles {
        internal const int MaximumTiles = 4096;

        internal PowerPointBackgroundTiles(byte[] image, string? contentType, double width, double height, string? alignment, double offsetX, double offsetY) {
            Image = image; ContentType = contentType; Width = width; Height = height; Alignment = alignment ?? "tl"; OffsetX = offsetX; OffsetY = offsetY;
        }

        internal byte[] Image { get; }
        internal string? ContentType { get; }
        internal double Width { get; }
        internal double Height { get; }
        internal string Alignment { get; }
        internal double OffsetX { get; }
        internal double OffsetY { get; }

        /// <summary>Lists the corners of the tiles that cover the slide, or null when there would be too many of them.</summary>
        internal IReadOnlyList<OfficePoint>? Place(double slideWidth, double slideHeight) {
            if (!(Width > 0D && Height > 0D) || slideWidth / Width * (slideHeight / Height) > MaximumTiles) return null;
            (double left, double top) = Anchor(Alignment, slideWidth - Width, slideHeight - Height);
            left = First(left + OffsetX, Width);
            top = First(top + OffsetY, Height);
            var corners = new List<OfficePoint>();
            // Every row needs a tile, or a slide without width would be walked row by row without an end.
            if (left >= slideWidth - 0.01D) return corners;
            for (int row = 0; top + row * Height < slideHeight - 0.01D; row++)
                for (int column = 0; left + column * Width < slideWidth - 0.01D; column++) {
                    if (corners.Count == MaximumTiles) return null;
                    corners.Add(new OfficePoint(left + column * Width, top + row * Height));
                }
            return corners;

            static double First(double position, double size) {
                double first = position - Math.Ceiling(position / size) * size;
                return first <= -size + 0.01D ? first + size : first;
            }
        }

        /// <summary>Finds the corner of a tile from an alignment such as <c>tl</c>, <c>ctr</c> or <c>b</c> and the room around it.</summary>
        internal static (double Left, double Top) Anchor(string alignment, double roomX, double roomY) {
            bool centered = alignment == "ctr";
            return (!centered && alignment.EndsWith("l", StringComparison.Ordinal) ? 0D : !centered && alignment.EndsWith("r", StringComparison.Ordinal) ? roomX : roomX / 2D,
                !centered && alignment.StartsWith("t", StringComparison.Ordinal) ? 0D : !centered && alignment.StartsWith("b", StringComparison.Ordinal) ? roomY : roomY / 2D);
        }
    }
}
