namespace OfficeIMO.PowerPoint {
    public partial class PowerPointSlide {
        /// <summary>
        ///     Adds an image from the given file path.
        /// </summary>
#pragma warning disable RS0026 // Existing overload shape; only the return type was renamed to PowerPointImage.
        [PowerForge.Fluent.FluentScope]
        public PowerPointImage AddImage(string imagePath, OfficeLength? left = null, OfficeLength? top = null, OfficeLength? width = null,
            OfficeLength? height = null) {
#pragma warning restore RS0026
            long nativeLeft = (left ?? OfficeLength.Emus(0L)).ToEmus();
            long nativeTop = (top ?? OfficeLength.Emus(0L)).ToEmus();
            long nativeWidth = (width ?? OfficeLength.Emus(914400L)).ToEmus();
            long nativeHeight = (height ?? OfficeLength.Emus(914400L)).ToEmus();
            ArgumentNullException.ThrowIfNull(imagePath);

            if (!File.Exists(imagePath)) {
                throw new FileNotFoundException("Image file not found.", imagePath);
            }
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(nativeWidth, nameof(width));
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(nativeHeight, nameof(height));

            using FileStream source = new(imagePath, FileMode.Open, FileAccess.Read);
            using MemoryStream? normalized = PowerPointImageNormalization.NormalizeHeicForEmbedding(source, OfficeIMO.Drawing.OfficeImageReader.FromExtension(imagePath));
            if (normalized != null) return AddImage(normalized, OfficeIMO.Drawing.OfficeImageFormat.Png, left, top, width, height);

            OfficeIMO.Drawing.OfficeImageFormat imageType = GetImagePartType(imagePath);
            if (imageType == OfficeIMO.Drawing.OfficeImageFormat.Svg) return AddImage(source, imageType, left, top, width, height);
            string imageExtension = PowerPointImageContentTypes.GetExtension(imageType, imagePath);
            byte[] imageBytes = OfficeIMO.Core.Internal.OfficeStreamReader.ReadAllBytes(source);
            return TryAddPackageImage(imageBytes, imageType, PowerPointImageContentTypes.For(imageType), imageExtension,
                nativeLeft, nativeTop, nativeWidth, nativeHeight)
                ?? throw new InvalidOperationException("The slide image could not be added.");
        }

        /// <summary>
        ///     Adds an image from the provided stream.
        /// </summary>
        /// <param name="image">Stream containing the image data.</param>
        /// <param name="imageType">Image format of the stream.</param>
        /// <param name="left">Left position as a physical length.</param>
        /// <param name="top">Top position as a physical length.</param>
        /// <param name="width">Width as a physical length.</param>
        /// <param name="height">Height as a physical length.</param>
#pragma warning disable RS0026 // Existing overload shape; only the return type was renamed to PowerPointImage.
        [PowerForge.Fluent.FluentScope]
        public PowerPointImage AddImage(Stream image,OfficeIMO.Drawing.OfficeImageFormat imageType, OfficeLength? left = null, OfficeLength? top = null,
            OfficeLength? width = null, OfficeLength? height = null) {
#pragma warning restore RS0026
            long nativeLeft = (left ?? OfficeLength.Emus(0L)).ToEmus();
            long nativeTop = (top ?? OfficeLength.Emus(0L)).ToEmus();
            long nativeWidth = (width ?? OfficeLength.Emus(914400L)).ToEmus();
            long nativeHeight = (height ?? OfficeLength.Emus(914400L)).ToEmus();
            ArgumentNullException.ThrowIfNull(image);
            if (!image.CanRead) {
                throw new ArgumentException("Image stream must be readable.", nameof(image));
            }
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(nativeWidth, nameof(width));
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(nativeHeight, nameof(height));

            using MemoryStream? normalized = PowerPointImageNormalization.NormalizeHeicForEmbedding(image, imageType);
            if (normalized != null) return AddImage(normalized, OfficeIMO.Drawing.OfficeImageFormat.Png, left, top, width, height);

            if (image.CanSeek) {
                image.Position = 0;
            }
            // An SVG picture stores its PNG fallback in the ordinary blip and the SVG in the Office 2016 blip extension.
            byte[] imageBytes = OfficeIMO.Core.Internal.OfficeStreamReader.ReadAllBytes(image);
            return TryAddPackageImage(imageBytes, imageType, PowerPointImageContentTypes.For(imageType),
                PowerPointImageContentTypes.GetExtension(imageType), nativeLeft, nativeTop, nativeWidth, nativeHeight)
                ?? throw new InvalidOperationException("The slide image could not be added.");
        }

        /// <summary>
        ///     Adds an image using a layout box.
        /// </summary>
        [PowerForge.Fluent.FluentScope]
        public PowerPointImage AddImage(string imagePath, PowerPointLayoutBox layout) {
            return AddImage(imagePath, layout.Left, layout.Top, layout.Width, layout.Height);
        }

        /// <summary>
        ///     Adds an image from a stream using a layout box.
        /// </summary>
        [PowerForge.Fluent.FluentScope]
        public PowerPointImage AddImage(Stream image, OfficeIMO.Drawing.OfficeImageFormat imageType, PowerPointLayoutBox layout) {
            return AddImage(image, imageType, layout.Left, layout.Top, layout.Width, layout.Height);
        }

        private static OfficeIMO.Drawing.OfficeImageFormat GetImagePartType(string imagePath) {
            return PowerPointImageFormatExtensions.FromImagePath(imagePath);
        }

    }
}
