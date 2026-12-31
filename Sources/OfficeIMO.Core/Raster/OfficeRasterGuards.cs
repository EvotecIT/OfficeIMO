namespace OfficeIMO.Drawing;

internal static class OfficeRasterGuards {
    internal const long MaxPixels = 50_000_000L;
    internal const int MaxEncodedBytes = 128 * 1024 * 1024;
    internal const long MaxDecodedBytes = 256L * 1024L * 1024L;
    /// <summary>The RGBA bytes of a picture with the most pixels.</summary>
    internal const long MaxRasterBytes = MaxPixels * 4L;

    internal static bool IsEncodedPayloadWithinLimits(int length) =>
        length > 0 && length <= MaxEncodedBytes;

    public static void EnsurePayloadWithinLimits(int length, string message) {
        if (length < 0 || length > MaxEncodedBytes) throw new FormatException(message);
    }

    public static bool TryEnsurePixelCount(int width, int height, out int pixels) =>
        TryEnsurePixelCount(width, height, MaxPixels, out pixels);

    public static bool TryEnsurePixelCount(int width, int height, long maximumPixels, out int pixels) {
        pixels = 0;
        if (width <= 0 || height <= 0) return false;
        long total = (long)width * height;
        if (total > int.MaxValue || (maximumPixels > 0 && total > maximumPixels)) return false;
        pixels = (int)total;
        return true;
    }

    public static int EnsurePixelCount(int width, int height, string message) {
        if (TryEnsurePixelCount(width, height, out int pixels)) return pixels;
        throw new FormatException(message);
    }

    public static int EnsureByteCount(long bytes, string message) {
        if (bytes <= 0 || bytes > int.MaxValue || bytes > MaxEncodedBytes) throw new FormatException(message);
        return (int)bytes;
    }

    public static int EnsureInt32ArrayLength(long elements, ref long aggregateBytes, string message) {
        return EnsureArrayLength(elements, sizeof(int), ref aggregateBytes, message);
    }

    public static int EnsureInt16ArrayLength(long elements, ref long aggregateBytes, string message) {
        return EnsureArrayLength(elements, sizeof(short), ref aggregateBytes, message);
    }

    public static int EnsureByteArrayLength(long elements, ref long aggregateBytes, string message) {
        return EnsureArrayLength(elements, sizeof(byte), ref aggregateBytes, message);
    }

    private static int EnsureArrayLength(long elements, int elementSize, ref long aggregateBytes, string message) {
        if (elements <= 0 || elements > int.MaxValue) throw new FormatException(message);
        long bytes;
        try {
            bytes = checked(elements * elementSize);
            aggregateBytes = checked(aggregateBytes + bytes);
        } catch (OverflowException) {
            throw new FormatException(message);
        }
        if (aggregateBytes > MaxDecodedBytes) throw new FormatException(message);
        return (int)elements;
    }

    public static byte[] AllocatePixelBuffer(int width, int height, string message) =>
        new byte[EnsurePixelCount(width, height, message)];

    public static byte[] AllocateRgba32(int width, int height, string message) {
        int pixels = EnsurePixelCount(width, height, message);
        return new byte[checked(pixels * 4)];
    }

    // For decoders that write every byte of the buffer before returning it.
    public static byte[] AllocateRgba32Uninitialized(int width, int height, string message) {
        int pixels = EnsurePixelCount(width, height, message);
#if NET8_0_OR_GREATER
        return GC.AllocateUninitializedArray<byte>(checked(pixels * 4));
#else
        return new byte[checked(pixels * 4)];
#endif
    }

    public static int EnsureOutputPixels(int width, int height, string message) {
        if (TryEnsurePixelCount(width, height, out int pixels)) return pixels;
        throw new ArgumentException(message);
    }

    public static int EnsureOutputBytes(long bytes, string message) {
        if (bytes <= 0 || bytes > int.MaxValue || bytes > MaxEncodedBytes) throw new ArgumentException(message);
        return (int)bytes;
    }
}
