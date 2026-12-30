using OfficeIMO.Drawing;

namespace OfficeIMO.Access {
    public sealed partial class AccessDesign {
        private const int BitmapLimit = 1024 * 1024;
        internal const int ImageTwipsPerPixel = 15;

        /// <summary>Adds an opaque bitmap to an ACE 12 form or report at its native 96 dpi size.</summary>
        /// <remarks>The layout stores a snapshot with up to 1 MiB of bitmap data in total.</remarks>
        public AccessDesign EmbeddedImage(string name, OfficeRasterImage image, OfficeLength left, OfficeLength top,
            AccessSection section = AccessSection.Detail) =>
            EmbeddedImage(name, image, AccessTwips.From(left, nameof(left)), AccessTwips.From(top, nameof(top)), section);

        internal AccessDesign EmbeddedImage(string name, OfficeRasterImage image, int left, int top,
            AccessSection section = AccessSection.Detail) {
            var bitmap = EncodeBitmap(image, RemainingBitmapBytes);
            return AddBitmap(name, bitmap, left, top, image.Width * ImageTwipsPerPixel, image.Height * ImageTwipsPerPixel, section);
        }

        internal static byte[] EncodeBitmap(OfficeRasterImage image, int limit = BitmapLimit) {
            if (image == null) throw new ArgumentNullException(nameof(image));
            int width = image.Width, height = image.Height;
            if (width > short.MaxValue / ImageTwipsPerPixel || height > short.MaxValue / ImageTwipsPerPixel)
                throw new ArgumentOutOfRangeException(nameof(image), "The bitmap exceeds native control dimensions.");
            int stride = (width * 3 + 3) & ~3;
            int length = stride * height;
            if (40 + length > limit)
                throw new NotSupportedException("The layout exceeds the 1 MiB embedded bitmap limit.");
            var pixels = image.ToSrgb().GetPixels(); // the bitmap has no place for a color profile
            using var output = new MemoryStream(40 + length);
            using var writer = new BinaryWriter(output);
            writer.Write(40); // BITMAPINFOHEADER
            writer.Write(width);
            writer.Write(height);
            writer.Write((short)1);
            writer.Write((short)24);
            writer.Write(0);
            writer.Write(length);
            writer.Write(3780);
            writer.Write(3780);
            writer.Write(0L);
            for (int y = height - 1; y >= 0; y--) {
                for (int x = 0; x < width; x++) {
                    int offset = 4 * (y * width + x);
                    if (pixels[offset + 3] != 255)
                        throw new ArgumentException("Supply an opaque bitmap.", nameof(image));
                    writer.Write(pixels[offset + 2]);
                    writer.Write(pixels[offset + 1]);
                    writer.Write(pixels[offset]);
                }
                for (int i = width * 3; i < stride; i++) writer.Write((byte)0);
            }
            return output.ToArray();
        }

        internal AccessDesign AddBitmap(string name, byte[] bitmap, int left, int top, int width, int height, AccessSection section) {
            if (bitmap.Length > RemainingBitmapBytes)
                throw new NotSupportedException("The layout exceeds the 1 MiB embedded bitmap limit.");
            return Add(103, name, null, null, left, top, width, height, section, bitmap: bitmap);
        }

        private int RemainingBitmapBytes => BitmapLimit - Controls.Sum(c => c.Bitmap?.Length ?? 0);
    }
}
