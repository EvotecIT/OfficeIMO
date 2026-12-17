namespace OfficeIMO.Drawing {
    /// <summary>How <see cref="OfficeRasterImage.Resize"/> fits and samples the image.</summary>
    /// <remarks>Stretch returns the requested size, Contain fits inside it without padding, and Cover fills it and crops the overflow evenly.
    /// Settings are read when the resize starts; later changes do not affect it.</remarks>
    [PowerForge.Fluent.Fluent]
    public sealed class OfficeRasterResizeOptions {
        /// <summary>Requested width or width bound; set by the resize call.</summary>
        internal int? Width { get; set; }
        /// <summary>Requested height or height bound; set by the resize call.</summary>
        internal int? Height { get; set; }
        /// <summary>How the image fills the requested size. The default is <see cref="OfficeImageFit.Stretch"/>.</summary>
        public OfficeImageFit Fit { get; set; } = OfficeImageFit.Stretch;
        /// <summary>Sampling filter. The default is bicubic.</summary>
        public OfficeRasterResamplingMode ResamplingMode { get; set; } = OfficeRasterResamplingMode.Bicubic;
        /// <summary>Color space in which samples are filtered.</summary>
        public OfficeRasterResamplingColorSpace ColorSpace { get; set; } = OfficeRasterResamplingColorSpace.EncodedSrgb;

        // Captures the caller's settings with the requested size. A zero dimension follows the other one's scale.
        internal static OfficeRasterResizeOptions ForSize(int sourceWidth, int sourceHeight, int width, int height, OfficeRasterResizeOptions? options) {
            if (width < 0) throw new ArgumentOutOfRangeException(nameof(width), "Resize dimensions cannot be negative.");
            if (height < 0) throw new ArgumentOutOfRangeException(nameof(height), "Resize dimensions cannot be negative.");
            if (width == 0 && height == 0) throw new ArgumentException("At least one resize dimension is required.", nameof(width));
            OfficeImageFit fit = options?.Fit ?? OfficeImageFit.Stretch;
            int? requestedWidth = width == 0 ? null : width;
            int? requestedHeight = height == 0 ? null : height;
            if (fit == OfficeImageFit.Stretch) {
                if (requestedWidth == null) requestedWidth = ScaleDimension(sourceWidth, height, sourceHeight);
                if (requestedHeight == null) requestedHeight = ScaleDimension(sourceHeight, width, sourceWidth);
            }
            return new OfficeRasterResizeOptions {
                Width = requestedWidth,
                Height = requestedHeight,
                Fit = fit,
                ResamplingMode = options?.ResamplingMode ?? OfficeRasterResamplingMode.Bicubic,
                ColorSpace = options?.ColorSpace ?? OfficeRasterResamplingColorSpace.EncodedSrgb
            };
        }

        private static int ScaleDimension(int sourceOther, int requested, int sourceSame) {
            double scaled = Math.Round((double)sourceOther * requested / sourceSame, MidpointRounding.AwayFromZero);
            if (scaled > int.MaxValue) throw new ArgumentOutOfRangeException(nameof(requested), "The scaled dimension is not representable.");
            return Math.Max(1, (int)scaled);
        }
    }
}
