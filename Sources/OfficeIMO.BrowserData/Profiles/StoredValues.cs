namespace OfficeIMO.BrowserData;

/// <summary>Reads the text files of a profile that hold settings and lists.</summary>
internal static class StoredText {
    private const int LongestName = 200;

    /// <summary>The file's text, or null when there is no such file.</summary>
    internal static string? Read(string path, long maximum, CancellationToken cancellationToken) =>
        ReadBytes(path, maximum, cancellationToken) is { } bytes ? Decode(bytes) : null;

    /// <summary>The file's bytes, or null when there is no such file. The check sees the opened file before anything is read from it.</summary>
    internal static byte[]? ReadBytes(string path, long maximum, CancellationToken cancellationToken, Action<FileStream>? check = null) {
        cancellationToken.ThrowIfCancellationRequested();
        if (!File.Exists(path)) return null;
        // The browser may be running, so the file is shared with it.
        using var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
        check?.Invoke(stream);
        return OfficeInvalidFile.Read(BrowserBookmarks.LimitOwner, () => OfficeStreamReader.ReadAllBytes(stream, cancellationToken, maximum));
    }

    internal static string Decode(byte[] bytes) => Encoding.UTF8.GetString(bytes).TrimStart('\uFEFF');

    /// <summary>
    /// Text for a person to read: without control characters, and without the invisible ones that can reorder or hide other text. Null when
    /// nothing is left.
    /// </summary>
    internal static string? Display(string? text, int maximum = LongestName) {
        if (text == null) return null;
        text = BookmarkText.Valid(text);
        var clean = new StringBuilder(Math.Min(text.Length, maximum + 2));
        for (int index = 0; index < text.Length; index++) {
            bool pair = char.IsHighSurrogate(text[index]);
            switch (CharUnicodeInfo.GetUnicodeCategory(text, index)) {
                // Two of these join letters and emoji.
                case UnicodeCategory.Format when text[index] is not ('\u200C' or '\u200D'):
                case UnicodeCategory.PrivateUse:
                    break;
                case UnicodeCategory.Control or UnicodeCategory.LineSeparator or UnicodeCategory.ParagraphSeparator:
                    if (clean.Length > 0) clean.Append(' ');
                    break;
                default:
                    clean.Append(text[index]);
                    if (pair) clean.Append(text[index + 1]);
                    break;
            }
            if (pair) index++;
            if (clean.Length > maximum) {
                clean.Length = char.IsHighSurrogate(clean[maximum - 1]) ? maximum - 1 : maximum;
                clean.Append('\u2026');
                break;
            }
        }
        string result = clean.ToString().Trim();
        return result.Length == 0 ? null : result;
    }
}

/// <summary>Counts what a reading leaves out. Messages and places come from this library, never from the content of a file.</summary>
internal sealed class StoredFindings {
    private readonly string _format;
    private readonly List<string> _order = new();
    private readonly Dictionary<string, (int Count, string? Location)> _findings = new(StringComparer.Ordinal);

    internal StoredFindings(string format) => _format = format;

    /// <param name="message">What is missing.</param>
    /// <param name="location">A file or setting this library names, or an id that was checked.</param>
    internal void Add(string message, string? location = null) {
        if (_findings.TryGetValue(message, out (int Count, string? Location) finding)) {
            _findings[message] = (finding.Count + 1, finding.Location);
            return;
        }
        _order.Add(message);
        _findings[message] = (1, location);
    }

    internal OfficeDiagnostic[] ToArray() => _order.Select(message => {
        (int count, string? location) = _findings[message];
        return BookmarkFindings.Diagnostic(message + (count == 1 ? "." : " (" + count.ToString(CultureInfo.InvariantCulture) + " times)."),
            OfficeConversionLossKind.Omission, location, _format);
    }).ToArray();
}

/// <summary>
/// One object of a browser's JSON file. It knows the names and places of its members. A value is parsed only when it is asked for by
/// name, so nothing else in the file gets any further. A value of another type counts as missing.
/// </summary>
internal sealed class StoredObject {
    private readonly Dictionary<string, JsonMembers.Member> _members = new(StringComparer.Ordinal);
    private Dictionary<string, JsonMembers.Member>? _anyCase;

    private StoredObject(IEnumerable<JsonMembers.Member> members) {
        // Browsers use the last one when a name comes twice.
        foreach (JsonMembers.Member member in members) _members[member.Name] = member;
    }

    /// <exception cref="InvalidDataException">The text isn't a JSON object. The message doesn't quote it.</exception>
    internal static StoredObject Parse(string json) => Read(JsonMembers.Read(json));

    /// <inheritdoc cref="Parse"/>
    internal static StoredObject? From(JsonMembers.Member member) => member.IsObject ? Read(member.Members) : null;

    private static StoredObject Read(IEnumerable<JsonMembers.Member> members) {
        try {
            return new StoredObject(members);
        } catch (InvalidDataException) {
            // The parser's own message can quote a character of the file.
            throw new InvalidDataException("The JSON is damaged.");
        }
    }

    internal bool TryGet(string name, out JsonMembers.Member member) => _members.TryGetValue(name, out member) && !member.IsNull;

    internal StoredObject? Object(string name) => _members.TryGetValue(name, out JsonMembers.Member member) ? From(member) : null;

    /// <summary>As <see cref="Object"/>, for the names of an extension's texts, whose case doesn't matter.</summary>
    internal StoredObject? ObjectIgnoringCase(string name) {
        if (_anyCase == null) {
            _anyCase = new Dictionary<string, JsonMembers.Member>(StringComparer.OrdinalIgnoreCase);
            foreach (KeyValuePair<string, JsonMembers.Member> entry in _members) _anyCase[entry.Key] = entry.Value;
        }
        return _anyCase.TryGetValue(name, out JsonMembers.Member member) ? From(member) : null;
    }

    internal string? Text(string name) => _members.TryGetValue(name, out JsonMembers.Member member) ? Text(member) : null;

    internal bool? Flag(string name) => _members.TryGetValue(name, out JsonMembers.Member member) ? Flag(member) : null;

    internal long? Whole(string name) => _members.TryGetValue(name, out JsonMembers.Member member) ? Whole(member) : null;

    internal IEnumerable<JsonMembers.Member>? Items(string name) => _members.TryGetValue(name, out JsonMembers.Member member) && member.IsArray ? member.Items : null;

    /// <summary>As <see cref="Items(string)"/>, and says when the member is there but isn't a list.</summary>
    internal IEnumerable<JsonMembers.Member>? Items(string name, ref bool isComplete) {
        isComplete &= !TryGet(name, out JsonMembers.Member member) || member.IsArray;
        return Items(name);
    }

    /// <summary>False when the member is there but isn't true or false.</summary>
    internal bool IsFlagOrMissing(string name) => !TryGet(name, out _) || Flag(name) != null;

    /// <summary>False when the member is there but isn't a whole number in this range.</summary>
    internal bool IsWholeOrMissing(string name, long minimum, long maximum) => !TryGet(name, out _) || Whole(name) is { } value && value >= minimum && value <= maximum;

    /// <summary>False when the member is there but isn't an object.</summary>
    internal bool IsObjectOrMissing(string name) => !TryGet(name, out JsonMembers.Member member) || member.IsObject;

    internal static string? Text(JsonMembers.Member member) => Scalar(member) is { Kind: JsonDataKind.String } value ? value.GetString() : null;

    internal static bool? Flag(JsonMembers.Member member) => Scalar(member) is { Kind: JsonDataKind.Boolean } value ? value.GetBoolean() : null;

    /// <summary>A whole number stored as a number or as text.</summary>
    internal static long? Whole(JsonMembers.Member member) {
        JsonData? value = Scalar(member);
        if (value?.Kind == JsonDataKind.String)
            return long.TryParse(value.GetString(), NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out long parsed) ? parsed : null;
        return value?.Kind == JsonDataKind.Number && value.TryGetDecimal(out decimal number) && number is >= long.MinValue and <= long.MaxValue && number == decimal.Truncate(number) ? (long)number : null;
    }

    private static JsonData? Scalar(JsonMembers.Member member) {
        if (member.IsObject || member.IsArray) return null;
        try {
            return JsonMembers.Parse(member.Text);
        } catch (InvalidDataException) {
            return null;
        }
    }
}
