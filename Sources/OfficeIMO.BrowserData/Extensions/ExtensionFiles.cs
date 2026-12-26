namespace OfficeIMO.BrowserData;

/// <summary>
/// Reads manifests and translations from a Chromium profile's Extensions folder. The paths come from a file that any program can
/// change, so only "id/version" below that folder is accepted, and nothing that is a link to another place.
/// </summary>
internal sealed class ExtensionFiles {
    private const long LargestFile = 4L * 1024L * 1024L, LargestTotal = 256L * 1024L * 1024L;

    private readonly BrowserProfile _profile;
    private readonly StoredFindings _findings;
    private readonly CancellationToken _cancellationToken;
    private long _read;

    internal ExtensionFiles(BrowserProfile profile, StoredFindings findings, CancellationToken cancellationToken) =>
        (_profile, _findings, _cancellationToken) = (profile, findings, cancellationToken);

    internal StoredObject? Manifest(string id, string path) => VersionFolder(id, path) is { } version ? Read(id, "Extensions", id, version, "manifest.json") : null;

    /// <summary>The extension's texts in the language the browser last showed, then its general form, the extension's own default and English.</summary>
    internal ExtensionMessages Messages(string id, string? path, string? current, string? standard) {
        var messages = new ExtensionMessages();
        if (path == null || VersionFolder(id, path) is not { } version) return messages;
        foreach (string locale in Locales(current, standard))
            if (Read(id, "Extensions", id, version, "_locales", locale, "messages.json") is { } file) messages.Add(file);
        return messages;
    }

    private static IEnumerable<string> Locales(string? current, string? standard) {
        var locales = new List<string>();
        Add(current);
        if (current?.IndexOfAny(new[] { '_', '-' }) is > 0 and int end) Add(current.Substring(0, end));
        Add(standard);
        Add("en");
        return locales.Distinct(StringComparer.Ordinal);

        void Add(string? locale) {
            if (locale is { Length: > 0 and <= 35 } && locale.All(static character => character is >= 'a' and <= 'z' or >= 'A' and <= 'Z' or >= '0' and <= '9' or '_' or '-'))
                locales.Add(locale.Replace('-', '_'));
        }
    }

    /// <summary>The name of the version's folder, or null when the stored path isn't exactly the extension's id and one folder.</summary>
    private static string? VersionFolder(string id, string path) {
        string[] parts = path.Split('/', '\\');
        return parts.Length == 2 && parts[0] == id && parts[1].Length is > 0 and <= 100 && parts[1] is not ("." or "..") && parts[1][parts[1].Length - 1] != '.'
            && parts[1].All(static character => character is >= '0' and <= '9' or >= 'a' and <= 'z' or >= 'A' and <= 'Z' or '.' or '_' or '-') ? parts[1] : null;
    }

    private StoredObject? Read(string id, params string[] names) {
        string path = _profile.Path;
        try {
            foreach (string name in names) {
                path = Path.Combine(path, name);
                if (!File.Exists(path) && !Directory.Exists(path)) return null;
            }
            if (HasLink(names)) return Linked();
            if (_read >= LargestTotal) {
                _findings.Add("The extensions' own files are too large together, so some details are missing", id);
                return null;
            }
            byte[]? bytes = StoredText.ReadBytes(path, LargestFile, _cancellationToken, stream => {
                // A folder could have become a link since. Nothing is read when the opened file isn't the one at this place.
                if (HasLink(names) || OfficePathIdentity.SupportsPhysicalIdentity
                    && !OfficePathIdentity.GetMetadata(path, stream.SafeFileHandle, true).Identity.Equals(OfficePathIdentity.GetMetadata(path, true).Identity)) throw new IOException();
            });
            if (bytes == null) return null;
            _read += bytes.Length;
            return StoredObject.Parse(StoredText.Decode(bytes));
        } catch (Exception exception) when (exception is IOException or InvalidDataException or UnauthorizedAccessException) {
            _findings.Add("An extension's manifest or translation couldn't be read, so some details are missing", id);
            return null;
        }

        StoredObject? Linked() {
            _findings.Add("An extension's folder or file is a link to another place, so its details aren't read", id);
            return null;
        }
    }

    private bool HasLink(string[] names) {
        string path = _profile.Path;
        foreach (string name in names) {
            path = Path.Combine(path, name);
            if ((File.GetAttributes(path) & FileAttributes.ReparsePoint) != 0) return true;
        }
        return false;
    }
}

/// <summary>Texts of an extension in one or more languages, the preferred one first.</summary>
internal sealed class ExtensionMessages {
    private const string Prefix = "__MSG_", Suffix = "__";
    private const int LongestText = 10_000, MostPlaceholders = 50;

    private readonly List<StoredObject> _files = new();

    internal void Add(StoredObject file) => _files.Add(file);

    /// <summary>The text a manifest value stands for, the value itself when it isn't a placeholder, or null when there is no such text.</summary>
    internal static string? Resolve(string? value, Lazy<ExtensionMessages> messages) {
        if (value == null || value.Length <= Prefix.Length + Suffix.Length || !value.StartsWith(Prefix, StringComparison.OrdinalIgnoreCase) || !value.EndsWith(Suffix, StringComparison.Ordinal)) return value;
        return messages.Value.Find(value.Substring(Prefix.Length, value.Length - Prefix.Length - Suffix.Length));
    }

    private string? Find(string name) {
        foreach (StoredObject file in _files) {
            try {
                if (file.ObjectIgnoringCase(name) is { } entry && entry.Text("message") is { } message) return Expand(message, entry);
            } catch (InvalidDataException) {
                // Another language may still have it.
            }
        }
        return null;
    }

    /// <summary>Puts the fixed text of "$name$" placeholders in. "$$" stands for one dollar sign.</summary>
    private static string Expand(string message, StoredObject entry) {
        if (message.IndexOf('$') < 0) return message;
        StoredObject? placeholders = entry.Object("placeholders");
        var text = new StringBuilder();
        int left = MostPlaceholders;
        for (int index = 0; index < message.Length && text.Length < LongestText; index++) {
            int end = message[index] == '$' ? message.IndexOf('$', index + 1) : -1;
            if (end == index + 1) text.Append('$');
            else if (end > 0 && left-- > 0 && placeholders?.ObjectIgnoringCase(message.Substring(index + 1, end - index - 1))?.Text("content") is { } content) text.Append(content);
            else {
                text.Append(message[index]);
                continue;
            }
            index = end;
        }
        return text.ToString();
    }
}
