namespace OfficeIMO.Reader;

internal static partial class DocumentReaderEngine {
    /// <summary>
    /// Retains a bounded prefix without separating the UTF-16 code units of a surrogate pair.
    /// A non-BMP Unicode scalar at a one-character boundary is retained intact.
    /// </summary>
    internal static string TruncateAdapterProjection(string value, int maxChars) {
        if (string.IsNullOrEmpty(value) || value.Length <= maxChars) return value;

        int length = Math.Max(1, maxChars);
        if (length < value.Length &&
            char.IsHighSurrogate(value[length - 1]) &&
            char.IsLowSurrogate(value[length])) {
            length = length == 1 ? 2 : length - 1;
        }

        return value.Substring(0, length);
    }

    /// <summary>
    /// Splits an adapter-owned text or Markdown projection into bounded pieces without
    /// discarding content or separating the UTF-16 code units of a surrogate pair.
    /// </summary>
    internal static IReadOnlyList<string> SplitAdapterProjection(string value, int maxChars) {
        return SplitAdapterProjection(value, maxChars, maxChars);
    }

    /// <summary>
    /// Splits an adapter-owned projection using separate first and subsequent part limits.
    /// A non-BMP Unicode scalar remains intact and may therefore occupy a two-code-unit part
    /// when the effective limit is one.
    /// </summary>
    internal static IReadOnlyList<string> SplitAdapterProjection(
        string value,
        int firstPartMaxChars,
        int subsequentPartMaxChars) {
        return EnumerateAdapterProjection(value, firstPartMaxChars, subsequentPartMaxChars).ToArray();
    }

    /// <summary>Changes the length of a part that would end between the two code units of a character: it is left out, or taken whole when it is the only one.</summary>
    internal static int KeepScalarWhole(string value, int offset, int length) {
        int boundary = offset + length;
        return boundary < value.Length && char.IsHighSurrogate(value[boundary - 1]) && char.IsLowSurrogate(value[boundary])
            ? length == 1 ? 2 : length - 1 : length;
    }

    /// <summary>Produces one bounded projection at a time so adapters can enforce chunk budgets before retaining a full split.</summary>
    internal static IEnumerable<string> EnumerateAdapterProjection(string value, int firstPartMaxChars, int subsequentPartMaxChars) {
        if (string.IsNullOrEmpty(value)) yield break;

        int firstLimit = Math.Max(1, firstPartMaxChars);
        int subsequentLimit = Math.Max(1, subsequentPartMaxChars);
        int offset = 0;
        int limit = firstLimit;
        while (offset < value.Length) {
            int length = Math.Min(limit, value.Length - offset);
            length = KeepScalarWhole(value, offset, length);

            yield return value.Substring(offset, length);
            offset += length;
            limit = subsequentLimit;
        }
    }
}
