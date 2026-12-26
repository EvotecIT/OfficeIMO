namespace OfficeIMO.BrowserData;

/// <summary>
/// The two files a Chromium browser keeps a profile's settings in. On Windows and macOS it moves those that other programs like to
/// change to "Secure Preferences". Both also hold accounts, tokens and site data, so callers ask for single values by name.
/// </summary>
internal sealed class ChromiumPreferences {
    internal const string Name = "Preferences", SecureName = "Secure Preferences";

    private readonly StoredObject[] _files;

    private ChromiumPreferences(StoredObject[] files, Exception? failure) => (_files, Failure) = (files, failure);

    /// <summary>Why one of the files couldn't be read, or null when each that is there could.</summary>
    internal Exception? Failure { get; }

    internal static ChromiumPreferences Open(BrowserProfile profile, long maximum, StoredFindings findings, CancellationToken cancellationToken) {
        var files = new List<StoredObject>();
        Exception? failure = null;
        // The protected file wins where a setting is in both.
        foreach (string name in new[] { SecureName, Name }) {
            try {
                if (StoredText.Read(profile.FileIn(name), maximum, cancellationToken) is not { } json) continue;
                files.Add(StoredObject.Parse(json));
            } catch (Exception exception) when (exception is InvalidDataException or IOException and not OfficeLimitExceededException or UnauthorizedAccessException) {
                failure ??= exception is InvalidDataException ? Damaged(name) : exception;
                findings.Add($"The profile's {name} file couldn't be read, so what it holds is missing", name);
            }
        }
        if (files.Count == 0) throw failure ?? new FileNotFoundException("The profile has no settings yet.", profile.FileIn(Name));
        return new ChromiumPreferences(files.ToArray(), failure);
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
        foreach (StoredObject file in _files) {
            StoredObject? current = file;
            for (int index = 0; index < names.Length - 1 && current != null; index++) {
                try {
                    current = current.Object(names[index]);
                } catch (InvalidDataException) {
                    current = null;
                }
            }
            if (current != null && current.TryGet(names[names.Length - 1], out JsonMembers.Member member)) yield return member;
        }
    }
}
