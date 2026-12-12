namespace OfficeIMO.Toml;

/// <summary>
/// Reuses the strings of short repeated keys and values (<c>name</c>, <c>version</c>, <c>"https://pypi.org/simple"</c>)
/// instead of allocating each occurrence. Strings are immutable, so one cache per thread serves every reader and
/// document on it; a slot holds the last string that hashed there.
/// </summary>
internal static class TomlStringCache {
    private const int Size = 512;
    internal const int MaxLength = 32;

    [ThreadStatic] private static string?[]? t_entries;

    /// <summary>Returns a string equal to <paramref name="text"/>, reused when the same text was seen recently.</summary>
    public static string Get(ReadOnlySpan<char> text) {
        if (text.Length > MaxLength) return text.ToString();
        if (text.Length == 0) return string.Empty;
        string?[] entries = t_entries ??= new string?[Size];
        uint hash = (uint)text.Length;
        int i = 0;
        // Group the same polynomial in fours to shorten the dependency chain.
        for (; i <= text.Length - 4; i += 4) {
            hash = unchecked(hash * 923521u + text[i] * 29791u + text[i + 1] * 961u + text[i + 2] * 31u + text[i + 3]);
        }
        for (; i < text.Length; i++) hash = unchecked(hash * 31 + text[i]);
        int slot = (int)((hash ^ (hash >> 15)) & (Size - 1));
        string? cached = entries[slot];
        if (cached != null && text.SequenceEqual(cached.AsSpan())) return cached;
        string created = text.ToString();
        entries[slot] = created;
        return created;
    }
}
