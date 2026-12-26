namespace OfficeIMO.BrowserData;

/// <summary>
/// The two files a Chromium browser keeps a profile's settings in. On Windows and macOS it moves those that other programs like to
/// change to "Secure Preferences". Both also hold accounts, tokens and site data, so callers ask for single values by name.
/// </summary>
internal sealed class ChromiumPreferences {
    internal const string Name = "Preferences", SecureName = "Secure Preferences";

    private readonly (string Name, StoredObject Content)[] _files;
    private readonly StoredFindings _findings;
    private readonly HashSet<string> _damaged = new(StringComparer.Ordinal);

    private ChromiumPreferences((string, StoredObject)[] files, Exception? failure, StoredFindings findings) => (_files, Failure, _findings) = (files, failure, findings);

    /// <summary>Why a file, or a part of one that was asked for so far, couldn't be read. Null when all of it could.</summary>
    internal Exception? Failure { get; private set; }

    internal static ChromiumPreferences Open(BrowserProfile profile, long maximum, StoredFindings findings, CancellationToken cancellationToken) {
        var files = new List<(string, StoredObject)>();
        Exception? failure = null;
        // The protected file wins where a setting is in both.
        foreach (string name in new[] { SecureName, Name }) {
            try {
                if (StoredText.Read(profile.FileIn(name), maximum, cancellationToken) is not { } json) continue;
                files.Add((name, StoredObject.Parse(json)));
            } catch (Exception exception) when (exception is InvalidDataException or IOException and not OfficeLimitExceededException or UnauthorizedAccessException) {
                failure ??= exception is InvalidDataException ? Damaged(name) : exception;
                findings.Add($"The profile's {name} file couldn't be read, so what it holds is missing", name);
            }
        }
        if (files.Count == 0) throw failure ?? new FileNotFoundException("The profile has no settings yet.", profile.FileIn(Name));
        return new ChromiumPreferences(files.ToArray(), failure, findings);
    }

    internal static OfficeInvalidFileException Damaged(string name) => new(BrowserBookmarks.LimitOwner, $"The profile's {name} file is damaged.");

    /// <summary>
    /// Finds a value by its path, such as "session.startup_urls". Settings of a signed-in account that isn't set up for sync are stored
    /// beside the profile's own and win over them.
    /// </summary>
    internal bool TryGet(string path, out JsonMembers.Member value) {
        foreach (string prefix in new[] { "account_values.", string.Empty })
            foreach (JsonMembers.Member member in All(prefix + path)) {
                value = member;
                return true;
            }
        value = default;
        return false;
    }

    /// <summary>The value in each file that has it, the protected file first.</summary>
    internal IEnumerable<JsonMembers.Member> All(string path) {
        string[] names = path.Split('.');
        foreach ((string file, StoredObject content) in _files) {
            StoredObject? current = content;
            for (int index = 0; index < names.Length - 1 && current != null; index++) {
                if (!current.TryGet(names[index], out JsonMembers.Member parent)) {
                    current = null;
                    break;
                }
                try {
                    current = StoredObject.From(parent) ?? throw new InvalidDataException();
                } catch (InvalidDataException) {
                    current = null;
                    Failure ??= Damaged(file);
                    // The names come from this library. Several settings can share the damaged part.
                    string part = string.Join(".", names, 0, index + 1);
                    if (_damaged.Add(file + "/" + part)) _findings.Add($"A part of the profile's {file} file is damaged, so what it holds is missing", part);
                }
            }
            if (current != null && current.TryGet(names[names.Length - 1], out JsonMembers.Member member)) yield return member;
        }
    }
}
