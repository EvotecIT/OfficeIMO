namespace OfficeIMO.Reader;

internal static partial class DocumentReaderEngine {
    /// <summary>
    /// Retains a bounded prefix without separating the UTF-16 code units of a surrogate pair.
    /// A non-BMP Unicode scalar at a one-character boundary is retained intact.
    /// </summary>
    internal static string TruncateAdapterProjection(string value, int maxChars) {
        if (string.IsNullOrEmpty(value) || value.Length <= maxChars) return value;

        return value.Substring(0, GetAdapterCutLength(value, 0, maxChars));
    }

    /// <summary>
    /// The length of the next part of a value: at most <paramref name="maxChars"/>, but never between the UTF-16 code units
    /// of a surrogate pair. A non-BMP Unicode scalar at a one-character limit stays whole.
    /// </summary>
    internal static int GetAdapterCutLength(string value, int offset, int maxChars) {
        int length = Math.Min(Math.Max(1, maxChars), value.Length - offset);
        int end = offset + length;
        if (end < value.Length && char.IsHighSurrogate(value[end - 1]) && char.IsLowSurrogate(value[end])) {
            length = length == 1 ? 2 : length - 1;
        }
        return length;
    }

    /// <summary>Whether a cut before this position separates two characters of one word.</summary>
    internal static bool IsInsideWord(string value, int position) =>
        position > 0 && position < value.Length && !char.IsWhiteSpace(value[position - 1]) && !char.IsWhiteSpace(value[position]);

    /// <summary>
    /// Splits a value at the last line break or else the last space of each part and trims the parts. A word longer than a
    /// part is cut, and the part after such a cut continues the previous one.
    /// </summary>
    internal static IReadOnlyList<(string Text, bool Continues)> SplitAdapterLines(string value, int maxChars) {
        var parts = new List<(string Text, bool Continues)>();
        int offset = 0;
        while (offset < value.Length) {
            int length = GetAdapterCutLength(value, offset, maxChars);
            int end = offset + length;
            if (end < value.Length) {
                int breakAt = value.LastIndexOf('\n', end - 1, length);
                if (breakAt <= offset) breakAt = value.LastIndexOf(' ', end - 1, length);
                if (breakAt > offset) length = breakAt - offset;
            }
            string part = value.Substring(offset, length).Trim();
            if (part.Length > 0) parts.Add((part, IsInsideWord(value, offset)));
            offset += length;
            while (offset < value.Length && char.IsWhiteSpace(value[offset])) offset++;
        }
        return parts;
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

    /// <summary>Produces one bounded projection at a time so adapters can enforce chunk budgets before retaining a full split.</summary>
    internal static IEnumerable<string> EnumerateAdapterProjection(string value, int firstPartMaxChars, int subsequentPartMaxChars) {
        if (string.IsNullOrEmpty(value)) yield break;

        int firstLimit = Math.Max(1, firstPartMaxChars);
        int subsequentLimit = Math.Max(1, subsequentPartMaxChars);
        int offset = 0;
        int limit = firstLimit;
        while (offset < value.Length) {
            int length = GetAdapterCutLength(value, offset, limit);
            yield return value.Substring(offset, length);
            offset += length;
            limit = subsequentLimit;
        }
    }
}
