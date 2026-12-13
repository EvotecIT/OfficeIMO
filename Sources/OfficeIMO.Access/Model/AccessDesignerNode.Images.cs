using OfficeIMO.Drawing;
using static OfficeIMO.Access.AccessNativeBinary;

namespace OfficeIMO.Access {
    public sealed partial class AccessDesignerNode {
        // Layout nodes are immutable. Repeated sections can share the same PNG snapshot
        // without exposing its bytes or retaining the database in a global cache.
        private byte[]? _reportPng;

        internal byte[] ReportPng(ref int remaining, CancellationToken token) {
            var bitmap = Properties.Single(p => p.NativeCode == 188).Payload;
            AccessControlDrawing.CountBitmap(bitmap.Length, ref remaining);
            var cached = Volatile.Read(ref _reportPng);
            if (cached != null) return cached;
            var encoded = AccessControlDrawing.EncodePng(bitmap.GetBytes(), token);
            return Interlocked.CompareExchange(ref _reportPng, encoded, null) ?? encoded;
        }

        /// <summary>Decodes a stored 4-bit, 8-bit or 24-bit bitmap from an image control without resolving picture names or links.</summary>
        /// <remarks>Returns false for unsupported storage, ambiguous properties or more than four million pixels.
        /// The returned raster is independent of the stored bytes. Scaling and visibility belong to the layout.</remarks>
        public bool TryDecodeEmbeddedImage(out OfficeRasterImage? image, CancellationToken cancellationToken = default) =>
            TryDecodeBitmap(out image, cancellationToken, allowIndexed: true);

        internal bool TryDecodeBitmap(out OfficeRasterImage? image, CancellationToken cancellationToken, bool allowIndexed) {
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
            return TryDecodeBitmap(picture.Payload.GetBytes(), out image, cancellationToken, allowIndexed);
        }

        internal static bool TryDecodeBitmap(byte[] bytes, out OfficeRasterImage? image, CancellationToken cancellationToken, bool allowIndexed) {
            image = null;
            if (bytes.Length is < 40 or > 16 * 1024 * 1024) return false;
            var options = new OfficeRasterDecodeOptions {
                MaximumDecodedPixels = 4_000_000,
                CancellationToken = cancellationToken
            };
            int depth = U16(bytes, 14);
            if (allowIndexed && depth is 4 or 8) {
                // Some 4-bit Access controls retain extra aligned bytes after the declared pixel data.
                long trailing = bytes.Length - 40L - (4 << depth) - I32(bytes, 20);
                if (trailing != 0 && (depth != 4 || trailing < 0 || trailing > 44 || trailing % 4 != 0)) return false;
                return OfficeDibReader.TryDecodeIndexed(bytes, options, out image);
            }
            if (I32(bytes, 0) != 40 || U16(bytes, 12) != 1 || U16(bytes, 14) != 24 ||
                I32(bytes, 16) != 0 || I32(bytes, 32) != 0 || I32(bytes, 36) != 0) return false;
            int width = I32(bytes, 4), height = I32(bytes, 8);
            if (width <= 0 || height <= 0 || (long)width * height > options.MaximumDecodedPixels) return false;
            int stride = (width * 3 + 3) & ~3;
            int length = bytes.Length - 40;
            // Some Access controls include a final pair of zero bytes in biSizeImage.
            int extra = length - stride * height;
            if (I32(bytes, 20) != length || extra != 0 &&
                (extra != 2 || bytes[bytes.Length - 2] != 0 || bytes[bytes.Length - 1] != 0)) return false;
            return OfficeDibReader.TryDecode(bytes, options, out image);
        }
    }
}
