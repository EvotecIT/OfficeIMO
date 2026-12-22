namespace OfficeIMO.Drawing;

public sealed partial class OfficeRasterImage {
    /// <summary>
    /// Creates an image for work that ends in this library, such as a page that is only encoded, reusing the pixels
    /// of an earlier image of the same size. Release it with <see cref="ReleaseTransientPixels"/>.
    /// </summary>
    internal static OfficeRasterImage CreateTransient(int width, int height, OfficeColor? background) {
        if (width <= 0 || height <= 0 || (long)width * height * 4L < TransientPixelBuffers.MinimumLength ||
            (long)width * height * 4L > TransientPixelBuffers.MaximumLength) {
            return new OfficeRasterImage(width, height, background);
        }
        OfficeRasterGuards.EnsureOutputPixels(width, height, "Image dimensions exceed the managed image limit.");
        byte[]? pixels = TransientPixelBuffers.Take(width * height * 4);
        if (pixels == null) return new OfficeRasterImage(width, height, background);
        var image = new OfficeRasterImage(width, height, pixels);
        if (background.HasValue) image.Fill(background.Value);
        else Array.Clear(pixels, 0, pixels.Length);
        return image;
    }

    /// <summary>
    /// Offers the pixels to later transient images and leaves this image without any, so a use after release fails
    /// instead of reading another image. Call it only when nothing else holds this image or its pixels.
    /// </summary>
    internal void ReleaseTransientPixels() {
        byte[] pixels = _pixels;
        _pixels = Array.Empty<byte>();
        if (pixels.Length >= TransientPixelBuffers.MinimumLength && pixels.Length <= TransientPixelBuffers.MaximumLength) {
            TransientPixelBuffers.Offer(pixels);
        }
    }

    /// <summary>
    /// Released pixel buffers, held weakly so that an idle process gives them back at the next full collection.
    /// Every page raster is a large-object allocation that must be zeroed and that brings a full collection closer.
    /// </summary>
    private static class TransientPixelBuffers {
        // Smaller buffers are ordinary short-lived allocations, and larger ones are too rare to be worth keeping.
        internal const int MinimumLength = 85_000;
        internal const int MaximumLength = 64 * 1024 * 1024;
        private static readonly WeakReference<byte[]>?[] Slots = new WeakReference<byte[]>?[8];
        private static int _next;

        internal static byte[]? Take(int length) {
            lock (Slots) {
                foreach (WeakReference<byte[]>? slot in Slots) {
                    if (slot != null && slot.TryGetTarget(out byte[]? pixels) && pixels != null && pixels.Length == length) {
                        slot.SetTarget(null!);
                        return pixels;
                    }
                }
            }
            return null;
        }

        internal static void Offer(byte[] pixels) {
            lock (Slots) {
                for (int index = 0; index < Slots.Length; index++) {
                    WeakReference<byte[]>? slot = Slots[index];
                    if (slot != null && slot.TryGetTarget(out _)) continue;
                    if (slot == null) Slots[index] = new WeakReference<byte[]>(pixels);
                    else slot.SetTarget(pixels);
                    return;
                }
                // Every slot holds a buffer of some size; replace them in turn so new sizes find room.
                Slots[_next]!.SetTarget(pixels);
                _next = (_next + 1) % Slots.Length;
            }
        }
    }
}
