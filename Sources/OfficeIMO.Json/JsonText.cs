namespace OfficeIMO.Json;

internal static class JsonText {
    /// <summary>Checks that each UTF-16 surrogate belongs to a complete pair.</summary>
    internal static bool IsWellFormedUtf16(string text) {
        for (int i = 0; i < text.Length; i++) {
            if (!char.IsSurrogate(text[i])) continue;
            if (i + 1 >= text.Length || !char.IsSurrogatePair(text[i], text[i + 1])) return false;
            i++;
        }
        return true;
    }
}
