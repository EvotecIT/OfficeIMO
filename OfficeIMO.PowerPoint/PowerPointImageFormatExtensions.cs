using OfficeIMO.Drawing;

namespace OfficeIMO.PowerPoint {
    internal static class PowerPointImageFormatExtensions {
        internal static OfficeImageFormat FromImagePath(string imagePath) {
            OfficeImageFormat format = OfficeImageReader.FromExtension(imagePath);
            return format == OfficeImageFormat.Unknown ? OfficeImageFormat.Png
                : format == OfficeImageFormat.Heic ? format : format.EnsurePowerPointImagePartSupport();
        }

        internal static OfficeImageFormat EnsurePowerPointImagePartSupport(this OfficeImageFormat format) {
            _ = PowerPointImageContentTypes.For(format);
            return format;
        }
    }
}
