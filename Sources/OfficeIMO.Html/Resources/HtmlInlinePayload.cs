namespace OfficeIMO.Html;

/// <summary>
/// Steps over the base64 payloads of data URIs. A stylesheet that embeds its fonts or images is
/// megabytes of text, and every pass over it would otherwise read each payload one character at a time.
/// </summary>
internal static class HtmlInlinePayload {
    // Shorter payloads cost less to read than to look ahead over.
    private const int MinimumLength = 64;
    private const string Marker = "base64";
#if NET8_0_OR_GREATER
    private static readonly System.Buffers.SearchValues<char> Base64Characters =
        System.Buffers.SearchValues.Create("ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/=");
#endif

    /// <summary>
    /// Returns the last character of the payload that <paramref name="comma"/> introduces, or
    /// <paramref name="comma"/> when there is nothing to step over. Only a payload that ends its URL
    /// qualifies: it holds base64 characters alone and is followed by a parenthesis or quote, so it cannot
    /// contain, start or finish a string, comment, escape, block, at-rule or function.
    /// </summary>
    internal static int SkipFrom(string text, int comma) {
        int start = comma + 1;
        if (comma < Marker.Length || text.Length - start < MinimumLength || text[comma] != ','
            || string.CompareOrdinal(text, comma - Marker.Length, Marker, 0, Marker.Length) != 0) return comma;
        int end = Base64End(text, start);
        return end - start >= MinimumLength && end < text.Length && text[end] is ')' or '"' or '\'' ? end - 1 : comma;
    }

    /// <summary>Returns the first index at or after <paramref name="start"/> whose character is outside the base64 alphabet.</summary>
    internal static int Base64End(string text, int start) {
#if NET8_0_OR_GREATER
        int length = text.AsSpan(start).IndexOfAnyExcept(Base64Characters);
        return length < 0 ? text.Length : start + length;
#else
        int end = start;
        while (end < text.Length && IsBase64Character(text[end])) end++;
        return end;
#endif
    }

#if !NET8_0_OR_GREATER
    private static bool IsBase64Character(char value) =>
        value >= 'a' && value <= 'z' || value >= 'A' && value <= 'Z' || value >= '/' && value <= '9'
        || value == '+' || value == '=';
#endif
}
