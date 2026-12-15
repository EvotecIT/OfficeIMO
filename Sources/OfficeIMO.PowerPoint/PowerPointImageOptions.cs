namespace OfficeIMO.PowerPoint {
    /// <summary>
    ///     Accessibility and link settings applied to a picture when it's added.
    /// </summary>
    public sealed class PowerPointImageOptions {
        /// <summary>Alternative text read by screen readers.</summary>
        public string? AltText { get; set; }

        /// <summary>Short accessible title for the picture.</summary>
        public string? AltTextTitle { get; set; }

        /// <summary>Marks the picture as decorative, so screen readers skip it.</summary>
        public bool Decorative { get; set; }

        /// <summary>Link opened when the picture is clicked during a slide show.</summary>
        public Uri? Hyperlink { get; set; }
    }

    internal static class PowerPointImageInput {
        internal static OfficeIMO.OfficeImageFormat Detect(byte[] image, string parameterName) {
            ArgumentNullException.ThrowIfNull(image, parameterName);
            if (OfficeIMO.OfficeImageReader.TryIdentifyByContent(image, null, out OfficeIMO.OfficeImageInfo info)
                && info.Format != OfficeIMO.OfficeImageFormat.Unknown) {
                return info.Format;
            }
            OfficeIMO.OfficeImageFormat signature = DetectSignature(image);
            if (signature != OfficeIMO.OfficeImageFormat.Unknown) return signature;
            throw new ArgumentException("The image format could not be detected from its content.", parameterName);
        }

        // Recognizes a format by its leading bytes when the full content check can't read the payload.
        private static OfficeIMO.OfficeImageFormat DetectSignature(byte[] image) {
            static bool StartsWith(byte[] data, int offset, params byte[] prefix) {
                if (data.Length < offset + prefix.Length) return false;
                for (int i = 0; i < prefix.Length; i++) if (data[offset + i] != prefix[i]) return false;
                return true;
            }

            if (StartsWith(image, 0, 0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A)) return OfficeIMO.OfficeImageFormat.Png;
            if (StartsWith(image, 0, 0xFF, 0xD8, 0xFF)) return OfficeIMO.OfficeImageFormat.Jpeg;
            if (StartsWith(image, 0, 0x47, 0x49, 0x46, 0x38)) return OfficeIMO.OfficeImageFormat.Gif;
            if (StartsWith(image, 0, 0x42, 0x4D)) return OfficeIMO.OfficeImageFormat.Bmp;
            if (StartsWith(image, 0, 0x49, 0x49, 0x2A, 0x00) || StartsWith(image, 0, 0x4D, 0x4D, 0x00, 0x2A)) return OfficeIMO.OfficeImageFormat.Tiff;
            if (StartsWith(image, 0, 0x01, 0x00, 0x00, 0x00) && StartsWith(image, 40, 0x20, 0x45, 0x4D, 0x46)) return OfficeIMO.OfficeImageFormat.Emf;
            if (StartsWith(image, 0, 0xD7, 0xCD, 0xC6, 0x9A)) return OfficeIMO.OfficeImageFormat.Wmf;
            return OfficeIMO.OfficeImageFormat.Unknown;
        }

        internal static byte[] ReadAll(Stream image, string parameterName) {
            ArgumentNullException.ThrowIfNull(image, parameterName);
            if (!image.CanRead) throw new ArgumentException("Image stream must be readable.", parameterName);
            if (image.CanSeek) image.Position = 0;
            return OfficeIMO.Core.Internal.OfficeStreamReader.ReadAllBytes(image);
        }

        internal static PowerPointImage Apply(PowerPointImage image, PowerPointImageOptions? options) {
            if (options == null) return image;
            if (options.AltText != null) image.AltText = options.AltText;
            if (options.AltTextTitle != null) image.AltTextTitle = options.AltTextTitle;
            if (options.Decorative) image.Decorative = true;
            if (options.Hyperlink != null) image.Hyperlink = options.Hyperlink;
            return image;
        }
    }
}
