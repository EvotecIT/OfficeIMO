namespace OfficeIMO.Email.Store;

/// <summary>The item description Zimbra writes to a <c>.meta</c> companion: a flat JSON object.</summary>
internal sealed class ZimbraItemMetadata {
    private const int MaxNesting = 32;
    private readonly Dictionary<string, string> _values;

    private ZimbraItemMetadata(Dictionary<string, string> values) => _values = values;

    internal int Type => (int)(Number("type") ?? 0);
    internal long? Id => Number("id");
    internal long? ParentId => Number("parent_id");
    internal long? FolderId => Number("folder_id");
    internal string? Name => Text("name");
    internal string? Subject => Text("subject");
    internal string? Sender => Text("sender");
    internal string Flags => Text("FlagStr") ?? string.Empty;
    internal string? Encoded => Text("metadata");
    /// <summary>Item date. Zimbra stores whole seconds.</summary>
    internal DateTimeOffset? Date => Time("date");
    internal DateTimeOffset? ChangeDate => Time("change_date");
    internal bool IsRead => !(Number("unread") > 0) && Flags.IndexOf('u') < 0;

    /// <summary>Reads a companion, or returns null when the bytes are not a Zimbra item description.</summary>
    internal static ZimbraItemMetadata? TryParse(byte[] bytes) {
        int start = bytes.Length >= 3 && bytes[0] == 0xEF && bytes[1] == 0xBB && bytes[2] == 0xBF ? 3 : 0;
        string text;
        try { text = new UTF8Encoding(false, true).GetString(bytes, start, bytes.Length - start); }
        catch (DecoderFallbackException) { text = Encoding.UTF8.GetString(bytes, start, bytes.Length - start); }
        var values = new Dictionary<string, string>(StringComparer.Ordinal);
        int position = 0;
        if (!TryReadObject(text, ref position, values)) return null;
        SkipSpace(text, ref position);
        if (position < text.Length) return null;
        var metadata = new ZimbraItemMetadata(values);
        return metadata.Type is > 0 and < 128 ? metadata : null;
    }

    /// <summary>Tag names, from the escaped name list of newer exports or the older tag string.</summary>
    internal IReadOnlyList<string> ReadTags(IReadOnlyDictionary<long, string>? tagsById) {
        string? names = Text("TagNames");
        if (!string.IsNullOrEmpty(names)) return SplitTagNames(names!);
        string? tags = Text("TagStr");
        if (string.IsNullOrWhiteSpace(tags)) return Array.Empty<string>();
        // Exports before Zimbra 6.0.6 list numeric tag identifiers instead of names.
        if (tags!.IndexOf(':') < 0 && tags.All(static character => character is >= '0' and <= '9' or ',' or ' ')) {
            var known = new List<string>();
            foreach (string part in tags.Split(',')) {
                if (tagsById != null && long.TryParse(part, NumberStyles.Integer, CultureInfo.InvariantCulture, out long id) &&
                    tagsById.TryGetValue(id, out string? name)) known.Add(name);
            }
            return known;
        }
        return tags.Split(new[] { ':' }, StringSplitOptions.RemoveEmptyEntries);
    }

    private static List<string> SplitTagNames(string value) {
        var result = new List<string>();
        var current = new StringBuilder();
        for (int index = 0; index <= value.Length; index++) {
            if (index == value.Length || value[index] == ':') {
                if (current.Length > 0) result.Add(current.ToString());
                current.Clear();
            } else {
                if (value[index] == '\\' && index + 1 < value.Length) index++;
                current.Append(value[index]);
            }
        }
        return result;
    }

    private string? Text(string name) => _values.TryGetValue(name, out string? value) ? value : null;

    private long? Number(string name) => long.TryParse(Text(name), NumberStyles.Integer,
        CultureInfo.InvariantCulture, out long value) ? value : null;

    private DateTimeOffset? Time(string name) => FromSeconds(Number(name));

    internal static DateTimeOffset? FromSeconds(long? seconds) => seconds is > 0 and <= 253402300799
        ? DateTimeOffset.FromUnixTimeSeconds(seconds.Value) : null;

    private static bool TryReadObject(string text, ref int position, Dictionary<string, string> values) {
        SkipSpace(text, ref position);
        if (!Take(text, ref position, '{')) return false;
        SkipSpace(text, ref position);
        if (Take(text, ref position, '}')) return true;
        while (true) {
            SkipSpace(text, ref position);
            if (!TryReadString(text, ref position, out string name)) return false;
            SkipSpace(text, ref position);
            if (!Take(text, ref position, ':') || !TryReadValue(text, ref position, 0, out string? value)) return false;
            if (value != null) values[name] = value;
            SkipSpace(text, ref position);
            if (Take(text, ref position, '}')) return true;
            if (!Take(text, ref position, ',')) return false;
        }
    }

    /// <summary>Reads a scalar as text. Null, arrays and objects give no value; Zimbra writes none that matter here.</summary>
    private static bool TryReadValue(string text, ref int position, int depth, out string? value) {
        value = null;
        SkipSpace(text, ref position);
        if (position >= text.Length || depth > MaxNesting) return false;
        char first = text[position];
        if (first == '"') {
            bool read = TryReadString(text, ref position, out string content);
            value = content;
            return read;
        }
        if (first is '{' or '[') {
            char close = first == '{' ? '}' : ']';
            position++;
            SkipSpace(text, ref position);
            if (Take(text, ref position, close)) return true;
            while (true) {
                SkipSpace(text, ref position);
                if (first == '{') {
                    if (!TryReadString(text, ref position, out _)) return false;
                    SkipSpace(text, ref position);
                    if (!Take(text, ref position, ':')) return false;
                }
                if (!TryReadValue(text, ref position, depth + 1, out _)) return false;
                SkipSpace(text, ref position);
                if (Take(text, ref position, close)) return true;
                if (!Take(text, ref position, ',')) return false;
            }
        }
        int start = position;
        while (position < text.Length && (char.IsLetterOrDigit(text[position]) || text[position] is '-' or '+' or '.')) position++;
        if (position == start) return false;
        string scalar = text.Substring(start, position - start);
        value = scalar == "null" ? null : scalar;
        return true;
    }

    private static bool TryReadString(string text, ref int position, out string value) {
        value = string.Empty;
        if (!Take(text, ref position, '"')) return false;
        var result = new StringBuilder();
        while (position < text.Length) {
            char character = text[position++];
            if (character == '"') { value = result.ToString(); return true; }
            if (character != '\\') { result.Append(character); continue; }
            if (position >= text.Length) return false;
            character = text[position++];
            switch (character) {
                case 'b': result.Append('\b'); break;
                case 'f': result.Append('\f'); break;
                case 'n': result.Append('\n'); break;
                case 'r': result.Append('\r'); break;
                case 't': result.Append('\t'); break;
                case 'u':
                    if (position + 4 > text.Length || !ushort.TryParse(text.Substring(position, 4), NumberStyles.AllowHexSpecifier,
                            CultureInfo.InvariantCulture, out ushort unit)) return false;
                    result.Append((char)unit);
                    position += 4;
                    break;
                default: result.Append(character); break;
            }
        }
        return false;
    }

    private static bool Take(string text, ref int position, char expected) {
        if (position >= text.Length || text[position] != expected) return false;
        position++;
        return true;
    }

    private static void SkipSpace(string text, ref int position) {
        while (position < text.Length && text[position] is ' ' or '\t' or '\r' or '\n') position++;
    }
}
