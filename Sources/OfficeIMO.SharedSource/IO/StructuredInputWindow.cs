namespace OfficeIMO;

internal static class StructuredInputWindow {
    // At the limit one more byte distinguishes EOF from oversized input. Never add one to long.MaxValue.
    internal static int ReadSize(int available, long consumed, long? limit) {
        if (limit is not long max || max - consumed >= available) return available;
        return (int)(max - consumed) + 1;
    }
}
