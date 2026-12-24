using System.Globalization;
using System.Text;

namespace OfficeIMO.Json;

/// <summary>
/// JSON Pointer (RFC 6901): text such as <c>/servers/0/name</c> that addresses one value inside a JSON document. The
/// empty pointer is the whole document; <c>~0</c> stands for <c>~</c> and <c>~1</c> for <c>/</c> inside a name.
/// </summary>
/// <example>
/// <code>JsonData? name = JsonPointer.Find(JsonData.Parse(json), "/servers/0/name");</code>
/// </example>
public static class JsonPointer {
    /// <summary>Gets the value a pointer addresses, or null when there is none.</summary>
    /// <exception cref="ArgumentNullException"><paramref name="data"/> or <paramref name="pointer"/> is null.</exception>
    /// <exception cref="FormatException"><paramref name="pointer"/> is not a JSON Pointer.</exception>
    public static JsonData? Find(JsonData data, string pointer) {
        if (data is null) throw new ArgumentNullException(nameof(data));
        if (pointer is null) throw new ArgumentNullException(nameof(pointer));
        string[] tokens = Parse(pointer, out string? error) ?? throw new FormatException("'" + pointer + "' is not a JSON Pointer: " + error + ".");
        JsonData current = data;
        foreach (string token in tokens) {
            if (current.Kind == JsonDataKind.Object) {
                if (!current.TryGetProperty(token, out current)) return null;
            } else if (current.Kind == JsonDataKind.Array && TryGetIndex(token, current.Items.Count, current.Items.Count, allowEnd: false, out int index)) {
                current = current.Items[index];
            } else {
                return null;
            }
        }
        return current;
    }

    /// <summary>Builds a pointer from property names and array indexes, escaping them where needed.</summary>
    /// <exception cref="ArgumentNullException"><paramref name="segments"/> or one of them is null.</exception>
    public static string Create(params string[] segments) {
        if (segments is null) throw new ArgumentNullException(nameof(segments));
        var text = new StringBuilder();
        foreach (string segment in segments) {
            text.Append('/');
            JsonPointerPath.AppendEscaped(text, segment ?? throw new ArgumentNullException(nameof(segments)));
        }
        return text.ToString();
    }

    /// <summary>
    /// Splits a pointer into its unescaped reference tokens. The empty pointer is the whole document and has no tokens.
    /// </summary>
    /// <returns><see langword="null"/> when the pointer is malformed, with the reason in <paramref name="error"/>.</returns>
    internal static string[]? Parse(string pointer, out string? error) {
        error = null;
        if (pointer.Length == 0) return Array.Empty<string>();
        if (pointer[0] != '/') {
            error = "a JSON Pointer is empty or starts with '/'";
            return null;
        }
        int count = 1;
        bool escaped = false;
        for (int i = 1; i < pointer.Length; i++) {
            char c = pointer[i];
            if (c == '/') count++;
            else if (c == '~') escaped = true;
        }
        var tokens = new string[count];
        int start = 1;
        for (int i = 0; i < count; i++) {
            int end = pointer.IndexOf('/', start);
            if (end < 0) end = pointer.Length;
            string token = tokens[i] = pointer.Substring(start, end - start);
            start = end + 1;
            if (!escaped) continue;
            for (int mark = token.IndexOf('~'); mark >= 0; mark = token.IndexOf('~', mark + 1)) {
                if (mark + 1 < token.Length && token[mark + 1] is '0' or '1') continue;
                error = "'~' is followed by '0' or '1' in a JSON Pointer";
                return null;
            }
            // Slashes first, so that ~01 becomes ~1.
            tokens[i] = token.Replace("~1", "/").Replace("~0", "~");
        }
        return tokens;
    }

    /// <summary>
    /// Reads a token as an array index: <c>0</c> or digits without a leading zero, below <paramref name="limit"/>. With
    /// <paramref name="allowEnd"/>, <c>-</c> stands for the index after the last item.
    /// </summary>
    internal static bool TryGetIndex(string token, int count, int limit, bool allowEnd, out int index) {
        index = -1;
        if (allowEnd && token == "-") {
            index = count;
            return true;
        }
        if (token.Length == 0 || token.Length > 10 || (token.Length > 1 && token[0] == '0')) return false;
        foreach (char c in token) {
            if (c < '0' || c > '9') return false;
        }
        if (!int.TryParse(token, NumberStyles.None, CultureInfo.InvariantCulture, out int value) || value >= limit) return false;
        index = value;
        return true;
    }

    /// <summary>Returns whether <paramref name="prefix"/> is a proper prefix of <paramref name="tokens"/>.</summary>
    internal static bool IsProperPrefix(string[] prefix, string[] tokens) {
        if (prefix.Length >= tokens.Length) return false;
        for (int i = 0; i < prefix.Length; i++) {
            if (!string.Equals(prefix[i], tokens[i], StringComparison.Ordinal)) return false;
        }
        return true;
    }

    /// <summary>Returns whether two token lists address the same location.</summary>
    internal static bool AreEqual(string[] left, string[] right) {
        if (left.Length != right.Length) return false;
        for (int i = 0; i < left.Length; i++) {
            if (!string.Equals(left[i], right[i], StringComparison.Ordinal)) return false;
        }
        return true;
    }
}
