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

        internal int ImageByteLength => _imageBytes?.Length ?? 0;

        /// <summary>Embedded image content type when <see cref="Kind"/> is <see cref="PowerPointSlideBackgroundKind.Image"/>.</summary>
        public string? ImageContentType { get; }

        /// <summary>Source crop of the embedded background image, as fractions trimmed from each edge.</summary>
        public OfficeImageSourceCrop ImageCrop { get; }

        /// <summary>First linear gradient color when <see cref="Kind"/> is <see cref="PowerPointSlideBackgroundKind.LinearGradient"/>.</summary>
        public OfficeColor? GradientStartColor { get; }

        /// <summary>Last linear gradient color when <see cref="Kind"/> is <see cref="PowerPointSlideBackgroundKind.LinearGradient"/>.</summary>
        public OfficeColor? GradientEndColor { get; }

        /// <summary>PowerPoint linear gradient angle in degrees when available.</summary>
        public double? GradientAngleDegrees { get; }

        /// <summary>Explanation for unsupported background fills.</summary>
        public string? UnsupportedReason { get; }

        internal static PowerPointSlideBackground None() =>
            new PowerPointSlideBackground(PowerPointSlideBackgroundKind.None, null, null, null, OfficeImageSourceCrop.None, null, null, null, null);

        internal static PowerPointSlideBackground SolidColor(OfficeColor color) =>
            new PowerPointSlideBackground(PowerPointSlideBackgroundKind.SolidColor, color, null, null, OfficeImageSourceCrop.None, null, null, null, null);

        internal static PowerPointSlideBackground Image(byte[] imageBytes, string? contentType, OfficeImageSourceCrop imageCrop = default) =>
            new PowerPointSlideBackground(PowerPointSlideBackgroundKind.Image, null, imageBytes, contentType, imageCrop, null, null, null, null);

        internal static PowerPointSlideBackground LinearGradient(OfficeColor startColor, OfficeColor endColor, double angleDegrees) =>
            new PowerPointSlideBackground(PowerPointSlideBackgroundKind.LinearGradient, null, null, null, OfficeImageSourceCrop.None, startColor, endColor, angleDegrees, null);

        internal static PowerPointSlideBackground Unsupported(string reason) =>
            new PowerPointSlideBackground(PowerPointSlideBackgroundKind.Unsupported, null, null, null, OfficeImageSourceCrop.None, null, null, null, reason);
    }
}
