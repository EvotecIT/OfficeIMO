using System.Text;

namespace OfficeIMO.Markdown;

/// <summary>
/// One reusable builder per thread for code that builds a string and returns it. A nested caller
/// that finds the builder taken gets a new one, so acquiring is always safe.
/// </summary>
internal static class MarkdownStringBuilderCache {
    private const int MaxRetainedCapacity = 64 * 1024;
    [ThreadStatic] private static StringBuilder? t_cached;

    internal static StringBuilder Acquire(int capacity = 16) {
        StringBuilder? builder = t_cached;
        if (builder != null && capacity <= builder.Capacity) {
            t_cached = null;
            builder.Clear();
            return builder;
        }

        return new StringBuilder(Math.Max(16, capacity));
    }

    internal static string GetStringAndRelease(StringBuilder builder) {
        string value = builder.ToString();
        Release(builder);
        return value;
    }

    /// <summary>Same result as <see cref="GetStringAndRelease"/> followed by <c>TrimEnd()</c>, without the untrimmed copy.</summary>
    internal static string GetTrimmedStringAndRelease(StringBuilder builder) {
        int length = builder.Length;
        while (length > 0 && char.IsWhiteSpace(builder[length - 1])) length--;
        builder.Length = length;
        return GetStringAndRelease(builder);
    }

    internal static bool HoldsText(StringBuilder builder, string text) {
        if (builder.Length != text.Length) return false;
        for (int i = 0; i < text.Length; i++) {
            if (builder[i] != text[i]) return false;
        }

        return true;
    }

    internal static void Release(StringBuilder builder) {
        if (builder.Capacity <= MaxRetainedCapacity) {
            t_cached = builder;
        }
    }

    // Whole-document output keeps its own, larger builder so a document write does not grow a
    // fresh builder chunk by chunk.
    private const int MaxRetainedDocumentCapacity = 256 * 1024;
    [ThreadStatic] private static StringBuilder? t_document;

    internal static StringBuilder AcquireDocument() {
        StringBuilder? builder = t_document;
        if (builder == null) {
            return new StringBuilder();
        }

        t_document = null;
        builder.Clear();
        return builder;
    }

    internal static string GetDocumentStringAndRelease(StringBuilder builder) {
        string value = builder.ToString();
        if (builder.Capacity <= MaxRetainedDocumentCapacity) {
            builder.Clear();
            t_document = builder;
        }

        return value;
    }
}
