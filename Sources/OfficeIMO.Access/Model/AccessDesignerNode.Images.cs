using OfficeIMO.Drawing;
using static OfficeIMO.Access.AccessNativeBinary;

namespace OfficeIMO.Access {
    public sealed partial class AccessDesignerNode {
        /// <summary>Decodes a stored 24-bit bitmap from an image control without resolving picture names or links.</summary>
        /// <remarks>Returns false for unsupported storage, ambiguous properties or more than four million pixels.
        /// The returned raster is independent of the stored bytes. Scaling and visibility belong to the layout.</remarks>
        public bool TryDecodeEmbeddedImage(out OfficeRasterImage? image, CancellationToken cancellationToken = default) {
            cancellationToken.ThrowIfCancellationRequested();
            image = null;
            if (NativeKind != 103 || IncludesDelta || Children.Count != 0) return false;
            AccessDesignerProperty? picture = null;
            foreach (var property in Properties) {
                if (property.NativeCode != 188) continue;
                if (picture != null || property.NativeId != 223 || property.NativeType != 11 ||
                    property.NativeDefaultWidth != 0xffff0000 || property.Payload.Length is < 40 or > 16 * 1024 * 1024)
                    return false;
                picture = property;
            }
            if (picture == null) return false;
            var bytes = picture.Payload.GetBytes();
            if (I32(bytes, 0) != 40 || U16(bytes, 12) != 1 || U16(bytes, 14) != 24 ||
                I32(bytes, 16) != 0 || I32(bytes, 32) != 0 || I32(bytes, 36) != 0) return false;
            int width = I32(bytes, 4), height = I32(bytes, 8);
            const int maximumPixels = 4_000_000;
            if (width <= 0 || height <= 0 || (long)width * height > maximumPixels) return false;
            int stride = (width * 3 + 3) & ~3;
            int length = bytes.Length - 40;
            // Some Access controls include a final pair of zero bytes in biSizeImage.
            int extra = length - stride * height;
            if (I32(bytes, 20) != length || extra != 0 &&
                (extra != 2 || bytes[bytes.Length - 2] != 0 || bytes[bytes.Length - 1] != 0)) return false;
            return OfficeDibReader.TryDecode(bytes, new OfficeRasterDecodeOptions {
                MaximumDecodedPixels = maximumPixels,
                CancellationToken = cancellationToken
            }, out image);
        }
    }
}
