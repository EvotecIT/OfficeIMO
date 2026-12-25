namespace OfficeIMO.Email.Store;

/// <summary>
/// A value of the type-specific metadata Zimbra keeps inside an item description. The encoding is bencoding whose
/// string lengths count UTF-16 characters: dictionaries, lists, integers and strings.
/// </summary>
internal sealed class ZimbraEncodedValue {
    private const int MaxNesting = 64;
    private static readonly ZimbraEncodedValue Empty = new ZimbraEncodedValue();
    private readonly Dictionary<string, ZimbraEncodedValue> _members = new Dictionary<string, ZimbraEncodedValue>(StringComparer.Ordinal);
    private readonly List<ZimbraEncodedValue> _items = new List<ZimbraEncodedValue>();

    internal string? Text { get; private set; }
    internal bool IsMap { get; private set; }
    internal IReadOnlyList<ZimbraEncodedValue> Items => _items;
    internal IReadOnlyDictionary<string, ZimbraEncodedValue> Members => _members;
    internal long? Number => long.TryParse(Text, NumberStyles.Integer, CultureInfo.InvariantCulture, out long value) ? value : null;
    internal bool IsTrue => Text is "1" or "true";

    internal bool Has(string name) => _members.ContainsKey(name);

    /// <summary>The named member, or an empty value so optional paths can be followed without checks.</summary>
    internal ZimbraEncodedValue this[string name] => _members.TryGetValue(name, out ZimbraEncodedValue? value) ? value : Empty;

    /// <summary>The numbered members Zimbra writes for a list: a count, then <c>prefix0</c>, <c>prefix1</c> and so on.</summary>
    internal IEnumerable<ZimbraEncodedValue> Numbered(string countName, string prefix) {
        long count = Math.Min(this[countName].Number ?? 0, _members.Count);
        for (int index = 0; index < count; index++) {
            if (_members.TryGetValue(prefix + index.ToString(CultureInfo.InvariantCulture), out ZimbraEncodedValue? value)) yield return value;
        }
    }

    /// <summary>Parses a complete value within <paramref name="maximumValues"/> values, or returns null when it is malformed.</summary>
    internal static ZimbraEncodedValue? TryParse(string? text, int maximumValues) {
        if (string.IsNullOrEmpty(text)) return null;
        int position = 0;
        int remaining = maximumValues;
        ZimbraEncodedValue? value = Parse(text!, ref position, 0, ref remaining);
        return position == text!.Length ? value : null;
    }

    private static ZimbraEncodedValue? Parse(string text, ref int position, int depth, ref int remaining) {
        if (position >= text.Length || depth > MaxNesting || --remaining < 0) return null;
        var result = new ZimbraEncodedValue();
        char kind = text[position];
        if (kind is 'd' or 'l') {
            position++;
            result.IsMap = kind == 'd';
            while (position < text.Length && text[position] != 'e') {
                string? key = null;
                if (result.IsMap && !TryReadString(text, ref position, out key)) return null;
                ZimbraEncodedValue? value = Parse(text, ref position, depth + 1, ref remaining);
                if (value == null) return null;
                if (result.IsMap) result._members[key!] = value;
                else result._items.Add(value);
            }
            if (position >= text.Length) return null;
            position++;
            return result;
        }
        if (kind == 'i') {
            int end = text.IndexOf('e', position + 1);
            if (end < 0 || end - position > 24) return null;
            result.Text = text.Substring(position + 1, end - position - 1);
            position = end + 1;
            return result.Text.Length > 0 ? result : null;
        }
        if (!TryReadString(text, ref position, out string? content)) return null;
        result.Text = content;
        return result;
    }

    private static bool TryReadString(string text, ref int position, out string? value) {
        value = null;
        int length = 0;
        int start = position;
        while (position < text.Length && text[position] is >= '0' and <= '9') {
            if (position - start >= 9) return false;
            length = length * 10 + (text[position++] - '0');
        }
        if (position == start || position >= text.Length || text[position] != ':') return false;
        position++;
        if (length > text.Length - position) return false;
        value = text.Substring(position, length);
        position += length;
        return true;
    }
}
