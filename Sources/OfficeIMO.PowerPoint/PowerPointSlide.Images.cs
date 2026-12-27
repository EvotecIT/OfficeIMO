namespace OfficeIMO.PowerPoint {
    public partial class PowerPointSlide {
        /// <summary>
        ///     Adds a picture from a file. The format is detected from the file.
        /// </summary>
        /// <param name="imagePath">Path to the image file.</param>
        /// <param name="left">Left position; 0 when omitted.</param>
        /// <param name="top">Top position; 0 when omitted.</param>
        /// <param name="width">Width; one inch when omitted.</param>
        /// <param name="height">Height; one inch when omitted.</param>
        /// <param name="options">Alternative text, decorative flag and link.</param>
#pragma warning disable RS0026 // Each overload takes a different image input.
        [PowerForge.Fluent.FluentScope]
        public PowerPointImage AddImage(string imagePath, OfficeLength? left = null, OfficeLength? top = null, OfficeLength? width = null,
            OfficeLength? height = null, PowerPointImageOptions? options = null) =>
            PowerPointImageInput.Apply(AddImageFromPath(imagePath, left, top, width, height), options);

        /// <summary>
        ///     Adds a picture from a stream. The format is detected from the content.
        /// </summary>
        /// <param name="image">Stream containing the image.</param>
        /// <param name="left">Left position; 0 when omitted.</param>
        /// <param name="top">Top position; 0 when omitted.</param>
        /// <param name="width">Width; one inch when omitted.</param>
        /// <param name="height">Height; one inch when omitted.</param>
        /// <param name="options">Alternative text, decorative flag and link.</param>
        [PowerForge.Fluent.FluentScope]
        public PowerPointImage AddImage(Stream image, OfficeLength? left = null, OfficeLength? top = null, OfficeLength? width = null,
            OfficeLength? height = null, PowerPointImageOptions? options = null) =>
            AddImage(PowerPointImageInput.ReadAll(image, nameof(image)), left, top, width, height, options);

        /// <summary>
        ///     Adds a picture from image bytes. The format is detected from the content.
        /// </summary>
        /// <param name="image">The image bytes.</param>
        /// <param name="left">Left position; 0 when omitted.</param>
        /// <param name="top">Top position; 0 when omitted.</param>
        /// <param name="width">Width; one inch when omitted.</param>
        /// <param name="height">Height; one inch when omitted.</param>
        /// <param name="options">Alternative text, decorative flag and link.</param>
        [PowerForge.Fluent.FluentScope]
        public PowerPointImage AddImage(byte[] image, OfficeLength? left = null, OfficeLength? top = null, OfficeLength? width = null,
            OfficeLength? height = null, PowerPointImageOptions? options = null) {
            OfficeIMO.OfficeImageFormat format = PowerPointImageInput.Detect(image, nameof(image));
            using var stream = new MemoryStream(image, writable: false);
            return PowerPointImageInput.Apply(AddImageFromStream(stream, format, left, top, width, height), options);
        }

        /// <summary>Adds a picture from a file into the given bounds.</summary>
        [PowerForge.Fluent.FluentScope]
        public PowerPointImage AddImage(string imagePath, OfficeRect bounds, PowerPointImageOptions? options = null) =>
            AddImage(imagePath, bounds.Left, bounds.Top, bounds.Width, bounds.Height, options);

        /// <summary>Adds a picture from a stream into the given bounds.</summary>
        [PowerForge.Fluent.FluentScope]
        public PowerPointImage AddImage(Stream image, OfficeRect bounds, PowerPointImageOptions? options = null) =>
            AddImage(image, bounds.Left, bounds.Top, bounds.Width, bounds.Height, options);

        /// <summary>Adds a picture from image bytes into the given bounds.</summary>
        [PowerForge.Fluent.FluentScope]
        public PowerPointImage AddImage(byte[] image, OfficeRect bounds, PowerPointImageOptions? options = null) =>
            AddImage(image, bounds.Left, bounds.Top, bounds.Width, bounds.Height, options);
#pragma warning restore RS0026

        private PowerPointImage AddImageFromPath(string imagePath, OfficeLength? left, OfficeLength? top, OfficeLength? width,
            OfficeLength? height) {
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
            using MemoryStream? normalized = PowerPointImageNormalization.NormalizeHeicForEmbedding(source, OfficeIMO.OfficeImageReader.FromExtension(imagePath));
            if (normalized != null) return AddImageFromStream(normalized, OfficeIMO.OfficeImageFormat.Png, left, top, width, height);

            OfficeIMO.OfficeImageFormat imageType = GetImagePartType(imagePath);
            if (imageType == OfficeIMO.OfficeImageFormat.Svg) return AddImageFromStream(source, imageType, left, top, width, height);
            string imageExtension = PowerPointImageContentTypes.GetExtension(imageType, imagePath);
            byte[] imageBytes = OfficeIMO.Core.Internal.OfficeStreamReader.ReadAllBytes(source);
            return TryAddPackageImage(imageBytes, imageType, PowerPointImageContentTypes.For(imageType), imageExtension,
                nativeLeft, nativeTop, nativeWidth, nativeHeight)
                ?? throw new InvalidOperationException("The slide image could not be added.");
        }

        internal PowerPointImage AddImageFromStream(Stream image, OfficeIMO.OfficeImageFormat imageType, OfficeLength? left,
            OfficeLength? top, OfficeLength? width, OfficeLength? height) {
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
            if (normalized != null) return AddImageFromStream(normalized, OfficeIMO.OfficeImageFormat.Png, left, top, width, height);

            if (image.CanSeek) {
                image.Position = 0;
            }
            // An SVG picture stores its PNG fallback in the ordinary blip and the SVG in the Office 2016 blip extension.
            byte[] imageBytes = OfficeIMO.Core.Internal.OfficeStreamReader.ReadAllBytes(image);
            return TryAddPackageImage(imageBytes, imageType, PowerPointImageContentTypes.For(imageType),
                PowerPointImageContentTypes.GetExtension(imageType), nativeLeft, nativeTop, nativeWidth, nativeHeight)
                ?? throw new InvalidOperationException("The slide image could not be added.");
        }

        /// <summary>Adds an image whose content key is already known; the bytes are not copied.</summary>
        internal PowerPointImage AddImageFromBytes(byte[] image, OfficeIMO.OfficeImageFormat imageType, string contentKey,
            long left, long top, long width, long height) {
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(width);
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(height);
            return TryAddPackageImage(image, imageType, PowerPointImageContentTypes.For(imageType),
                PowerPointImageContentTypes.GetExtension(imageType), left, top, width, height, contentKey)
                ?? throw new InvalidOperationException("The slide image could not be added.");
        }

        private static OfficeIMO.OfficeImageFormat GetImagePartType(string imagePath) {
            return PowerPointImageFormatExtensions.FromImagePath(imagePath);
        }

    }
}
