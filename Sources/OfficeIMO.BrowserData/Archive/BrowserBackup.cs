using System.Security.Cryptography;
using OfficeIMO.Archives;
using static OfficeIMO.BrowserData.JsonBookmarkFields;

namespace OfficeIMO.BrowserData;

/// <summary>A backup of the bookmarks, and on request the history, of one or more browser profiles in one ZIP file.</summary>
/// <remarks>
/// The file isn't encrypted and shows which sites its owner bookmarked or visited, so keep it where only they can read it. It holds
/// bookmarks, profile names, browser versions, and history when <see cref="BrowserBackupOptions.History"/> asks for it. Passwords, cookies, form data, payment cards, sessions, settings, extensions and sync
/// data are never part of it.
/// </remarks>
public sealed class BrowserBackup {
    private const string ManifestName = "manifest.json", FormatName = "officeimo-browser-backup";
    private const int FormatVersion = 1;

    private BrowserBackup(DateTimeOffset created, IReadOnlyList<BrowserBackupProfile> profiles, IReadOnlyList<OfficeDiagnostic> diagnostics) =>
        (Created, Profiles, Diagnostics) = (created, profiles, diagnostics);

    /// <summary>When the backup was made.</summary>
    public DateTimeOffset Created { get; }

    /// <summary>The profiles in the backup.</summary>
    public IReadOnlyList<BrowserBackupProfile> Profiles { get; }

    /// <summary>What the backup is missing or changed, recorded when it was made. A profile that couldn't be read is named here.</summary>
    public IReadOnlyList<OfficeDiagnostic> Diagnostics { get; }

    /// <summary>The backup file, or null when it was loaded from a stream.</summary>
    public string? FilePath { get; private set; }

    /// <summary>Backs up the bookmarks of the given profiles and checks the written file.</summary>
    /// <remarks>
    /// Browsers may keep running. A profile whose bookmarks can't be read is left out and listed in <see cref="Diagnostics"/>, or
    /// refuses the backup under <see cref="OfficeLossPolicy.Fail"/>. When its history can be saved, the profile is in the backup
    /// with <see cref="BrowserBackupProfile.HasBookmarks"/> false. On Linux and macOS only the current user can read the file.
    /// </remarks>
    /// <param name="profiles">Profiles from <see cref="BrowserProfile.Find"/>.</param>
    /// <param name="path">Destination ZIP file.</param>
    /// <param name="options">Backup settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the backup before the destination changes.</param>
    /// <exception cref="InvalidOperationException">None of the profiles has anything that can be backed up.</exception>
    public static BrowserBackup Create(IEnumerable<BrowserProfile> profiles, string path, BrowserBackupOptions? options = null,
        CancellationToken cancellationToken = default) => OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => {
            ArgumentNullException.ThrowIfNull(profiles);
            ArgumentException.ThrowIfNullOrWhiteSpace(path);
            BrowserBackupOptions settings = BrowserBackupOptions.Snapshot(options);
            var saved = new OfficeSaveReport("Browser backup");
            var content = new BackupContent(DateTimeOffset.UtcNow);
            foreach (BrowserProfile profile in profiles) content.Add(profile, settings, saved, cancellationToken);
            saved.ThrowIfRefused(settings.LossPolicy, "Some bookmarks can't be backed up.");
            if (content.ProfileCount == 0) throw new InvalidOperationException("None of the profiles has anything to back up. " + string.Join(" ", saved.Losses));

            byte[] archive = OfficeOutputBytes.Check(content.ToArchive(saved.ToStream("ZIP", content.ProfileCount).Diagnostics, cancellationToken), settings);
            var limits = new BrowserBackupLoadOptions { MaxInputBytes = long.MaxValue, MaxExpandedBytes = long.MaxValue, MaxEntryCount = int.MaxValue };
            BrowserBackup backup = Read(archive, limits, cancellationToken);
            string fullPath = Path.GetFullPath(path);
            BookmarkStore.WritePrivate(fullPath, archive, settings.FileConflict, cancellationToken);
            if (!File.ReadAllBytes(fullPath).SequenceEqual(archive)) throw new IOException($"The backup '{fullPath}' doesn't hold what was written. Make it again on another disk.");
            backup.FilePath = fullPath;
            report = saved.ToPath(fullPath, content.ProfileCount);
            return backup;
        });

    /// <summary>Opens a backup and checks every file in it against the manifest.</summary>
    /// <param name="path">Backup file.</param>
    /// <param name="options">Limits and report callback, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the load.</param>
    /// <exception cref="OfficeInvalidFileException">The file isn't a backup, or its content doesn't match its checksums.</exception>
    public static BrowserBackup Load(string path, BrowserBackupLoadOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.LoadDocument(BrowserBookmarks.LimitOwner, options?.OnReport, () => {
            ArgumentException.ThrowIfNullOrWhiteSpace(path);
            BrowserBackupLoadOptions settings = (options ?? new BrowserBackupLoadOptions()).Snapshot();
            using var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read);
            BrowserBackup backup = Read(OfficeStreamReader.ReadAllBytes(stream, cancellationToken, settings.MaxInputBytes), settings, cancellationToken);
            backup.FilePath = Path.GetFullPath(path);
            return backup;
        }, static backup => backup.Diagnostics);

    /// <summary>Opens a backup from a stream, which stays open, and checks every file in it against the manifest.</summary>
    /// <param name="stream">Readable stream with a backup.</param>
    /// <param name="options">Limits and report callback, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the load.</param>
    public static BrowserBackup Load(Stream stream, BrowserBackupLoadOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.LoadDocument(BrowserBookmarks.LimitOwner, options?.OnReport, () => {
            ArgumentNullException.ThrowIfNull(stream);
            BrowserBackupLoadOptions settings = (options ?? new BrowserBackupLoadOptions()).Snapshot();
            return Read(OfficeStreamReader.ReadAllBytes(stream, cancellationToken, settings.MaxInputBytes), settings, cancellationToken);
        }, static backup => backup.Diagnostics);

    private static BrowserBackup Read(byte[] archive, BrowserBackupLoadOptions options, CancellationToken cancellationToken) {
        var files = new Dictionary<string, byte[]>(StringComparer.Ordinal);
        using (var reader = ArchiveReader.Open(new MemoryStream(archive, writable: false), new ArchiveReaderOptions {
            MaxInputBytes = options.MaxInputBytes, MaxEntryCount = options.MaxEntryCount, MaxExpandedBytes = options.MaxExpandedBytes, MaxEntryBytes = options.MaxExpandedBytes
        }, cancellationToken)) {
            if (reader.Entries.Any(static entry => entry.Kind != ArchiveEntryKind.File || !IsSafe(entry.Path)))
                throw new InvalidDataException("The backup holds an entry that isn't a plain file inside it.");
            foreach (ArchiveEntryData entry in reader.ReadFiles(null, cancellationToken)) {
                if (files.ContainsKey(entry.Entry.Path)) throw new InvalidDataException($"The backup holds '{entry.Entry.Path}' twice.");
                files.Add(entry.Entry.Path, entry.Bytes.ToArray());
            }
        }
        if (!files.TryGetValue(ManifestName, out byte[]? bytes)) throw new InvalidDataException("The file isn't a browser backup: it has no manifest.");
        files.Remove(ManifestName);
        JsonData manifest = JsonMembers.Parse(BookmarkReader.Json(bytes));
        if (manifest.Text("format") != FormatName) throw new InvalidDataException("The file isn't a browser backup.");
        long version = manifest.Whole("version") ?? 0;
        if (version > FormatVersion) throw new NotSupportedException($"The backup uses format version {version}; this version of OfficeIMO.BrowserData reads up to {FormatVersion}.");
        if (version < 1 || Date(manifest, "created") is not { } created) throw new InvalidDataException("The backup's manifest is damaged.");

        Verify(manifest, files);
        var used = new HashSet<string>(StringComparer.Ordinal);
        BrowserBackupProfile[] profiles = Items(manifest, "profiles").Select(profile => BrowserBackupProfile.Read(profile, files, used)).ToArray();
        OfficeDiagnostic[] diagnostics = Items(manifest, "findings").Select(static finding => new OfficeDiagnostic(
            finding.Text("code") is { Length: > 0 } code ? code : "browser-notice", OfficeDiagnosticSeverity.Warning, finding.Text("message") ?? string.Empty,
            finding.Text("location"), BookmarkFindings.Format,
            Enum.TryParse(finding.Text("loss"), out OfficeConversionLossKind kind) && OfficeRuntimeCompatibility.IsDefined(kind) ? kind : OfficeConversionLossKind.None)).ToArray();
        return new BrowserBackup(created, profiles, diagnostics);
    }

    private static void Verify(JsonData manifest, Dictionary<string, byte[]> files) {
        var listed = new HashSet<string>(StringComparer.Ordinal);
        foreach (JsonData file in Items(manifest, "files")) {
            string path = file.Text("path") ?? string.Empty;
            if (!listed.Add(path) || !files.TryGetValue(path, out byte[]? content)) throw new InvalidDataException($"The backup's file '{path}' is missing.");
            if (file.Whole("length") != content.Length || !string.Equals(file.Text("sha256"), Hash(content), StringComparison.OrdinalIgnoreCase))
                throw new InvalidDataException($"The backup's file '{path}' doesn't match its checksum.");
        }
        if (files.Keys.FirstOrDefault(path => !listed.Contains(path)) is { } extra) throw new InvalidDataException($"The backup holds '{extra}', which its manifest doesn't list.");
    }

    // Nothing is unpacked to disk under these names. They are still checked, because other tools may do so.
    private static bool IsSafe(string path) =>
        path.Length > 0 && path.IndexOfAny(new[] { '\\', ':', '\0' }) < 0 && path.Split('/').All(static part => part.Length > 0 && part is not ("." or ".."));

    internal static IReadOnlyList<JsonData> Items(JsonData data, string name) =>
        data.TryGetProperty(name, out JsonData value) && value.Kind == JsonDataKind.Array ? value.Items : Array.Empty<JsonData>();

    private static DateTimeOffset? Date(JsonData data, string name) =>
        DateTimeOffset.TryParse(data.Text(name), CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal, out DateTimeOffset date) ? date : null;

    private static string Hash(byte[] content) {
        using SHA256 algorithm = SHA256.Create();
        return ChromiumFormat.Hex(algorithm.ComputeHash(content));
    }

    /// <summary>The files and manifest of a backup being made.</summary>
    private sealed class BackupContent {
        private readonly DateTimeOffset _created;
        private readonly List<JsonData> _profiles = new(), _files = new();
        private readonly List<ArchiveWriteEntry> _entries = new();

        internal BackupContent(DateTimeOffset created) => _created = created;

        internal int ProfileCount => _profiles.Count;

        internal void Add(BrowserProfile profile, BrowserBackupOptions options, OfficeSaveReport saved, CancellationToken cancellationToken) {
            string label = $"{profile.Browser} profile \"{profile.Name}\"";
            StoredBookmarks? stored = null;
            try {
                stored = OfficeInvalidFile.Read(BrowserBookmarks.LimitOwner,
                    () => BookmarkStore.For(profile).Read(new BrowserBookmarksLoadOptions().Snapshot(), cancellationToken));
                // An empty older copy says nothing about the bookmarks the browser has now.
                if (!stored.IsCurrent && !stored.Bookmarks.Nodes().Any())
                    throw new NotSupportedException(string.Join(" ", new[] { "Only an older copy without any bookmarks can be read." }.Concat(stored.Bookmarks.LoadDiagnostics.Select(static diagnostic => diagnostic.Message))));
            } catch (Exception exception) when (exception is IOException or UnauthorizedAccessException or NotSupportedException) {
                stored = null;
                saved.Add(BookmarkFindings.Diagnostic($"The bookmarks of the {label} aren't in the backup: {Reason(exception, profile)}", OfficeConversionLossKind.Omission, profile.Name));
            }
            string folder = "profiles/" + (ProfileCount + 1).ToString(CultureInfo.InvariantCulture) + "/";
            JsonData? history = options.History == null ? null : AddHistory(profile, folder, label, options.History, saved, cancellationToken);
            if (stored == null && history == null) return;
            var fields = new List<KeyValuePair<string, JsonData>> {
                Field("browser", profile.Browser.ToString()), Field("name", profile.Name), Field("folder", Path.GetFileName(profile.Path)), Field(BrowserBackupProfile.HasBookmarksField, JsonData.CreateBoolean(stored != null))
            };
            if (profile.BrowserVersion != null) fields.Insert(1, Field("browserVersion", profile.BrowserVersion));
            if (stored != null) AddBookmarks(fields, stored, profile, folder, label, options, saved, cancellationToken);
            if (history is { } entry) fields.Add(new KeyValuePair<string, JsonData>("history", entry));
            _profiles.Add(JsonData.CreateObject(fields));
        }

        private void AddBookmarks(List<KeyValuePair<string, JsonData>> fields, StoredBookmarks stored, BrowserProfile profile, string folder, string label, BrowserBackupOptions options,
            OfficeSaveReport saved, CancellationToken cancellationToken) {
            BrowserBookmarks bookmarks = stored.Bookmarks;
            saved.Add(bookmarks.LoadDiagnostics.Select(diagnostic => BookmarkFindings.Diagnostic(label + ": " + diagnostic.Message, diagnostic.LossKind, diagnostic.Location)));
            // The Firefox format holds everything the model does. The HTML opens in any browser, without this library, and restores don't use it.
            var findings = new BookmarkFindings(isForBackup: true);
            string portable = AddFile(folder + "bookmarks.json", BookmarkWriter.Write(bookmarks, BrowserBookmarkFormat.FirefoxJson, findings, cancellationToken), _created);
            string html = AddFile(folder + "bookmarks.html", BookmarkWriter.Write(bookmarks, BrowserBookmarkFormat.NetscapeHtml, new BookmarkFindings(), cancellationToken), _created);
            var originals = new List<JsonData>();
            if (options.IncludeOriginalFiles) {
                foreach (StoredFile file in stored.Originals) originals.Add(JsonData.CreateString(AddFile(folder + "original/" + file.Name, file.Content, file.Modified)));
                if (originals.Count == 0 && bookmarks.HasSyncData) {
                    saved.Add(BookmarkFindings.Diagnostic($"{label}: the browser's own file holds sync data, so only the bookmarks read from it are in the backup.",
                        OfficeConversionLossKind.None, profile.Name));
                }
            }
            // Without the browser's own file the portable one is all a restore has.
            if (originals.Count == 0) saved.Add(findings.Diagnostics.Select(finding => BookmarkFindings.Diagnostic(label + ": " + finding.Message, finding.LossKind, finding.Location)));
            fields.AddRange(new[] {
                Field("bookmarkCount", bookmarks.GetBookmarks().Count), Field("bookmarks", portable), Field("html", html), Field("originals", JsonData.CreateArray(originals))
            });
        }

        private JsonData? AddHistory(BrowserProfile profile, string folder, string label, BrowserHistoryLoadOptions options, OfficeSaveReport saved, CancellationToken cancellationToken) {
            var findings = new HistoryFindings();
            byte[] visits, downloads;
            long visitCount, downloadCount;
            try {
                using BrowserHistory history = profile.LoadHistory(options, cancellationToken);
                visits = SavedHistory.Write(HistoryTable.Visits, history.Visits(findings, cancellationToken), out visitCount);
                downloads = SavedHistory.Write(HistoryTable.Downloads, history.Downloads(findings, cancellationToken), out downloadCount);
            } catch (Exception exception) when (exception is IOException or UnauthorizedAccessException or NotSupportedException) {
                saved.Add(BookmarkFindings.Diagnostic($"The history of the {label} isn't in the backup: {Reason(exception, profile)}", OfficeConversionLossKind.Omission, profile.Name, HistoryFindings.Format));
                return null;
            }
            saved.Add(findings.Diagnostics.Select(diagnostic => BookmarkFindings.Diagnostic(label + ": " + diagnostic.Message, diagnostic.LossKind, profile.Name, HistoryFindings.Format)));
            return JsonData.CreateObject(new[] {
                Field("visits", AddFile(folder + "history/visits.jsonl", visits, _created)), Field("visitCount", visitCount),
                Field("downloads", AddFile(folder + "history/downloads.jsonl", downloads, _created)), Field("downloadCount", downloadCount)
            });
        }

        private static string Reason(Exception exception, BrowserProfile profile) => exception.Message.Replace(profile.Path, Path.GetFileName(profile.Path));

        private string AddFile(string path, byte[] content, DateTimeOffset modified) {
            _entries.Add(ArchiveWriteEntry.File(path, content, modified));
            _files.Add(JsonData.CreateObject(new[] {
                Field("path", path), Field("length", content.LongLength), Field("sha256", Hash(content)), Field("modified", BookmarkText.Iso(modified))
            }));
            return path;
        }

        internal byte[] ToArchive(IReadOnlyList<OfficeDiagnostic> diagnostics, CancellationToken cancellationToken) {
            byte[] manifest = Bytes(JsonData.CreateObject(new[] {
                Field("format", FormatName), Field("version", FormatVersion), Field("created", BookmarkText.Iso(_created)),
                Field("profiles", JsonData.CreateArray(_profiles)), Field("files", JsonData.CreateArray(_files)),
                Field("findings", JsonData.CreateArray(diagnostics.Select(static diagnostic => JsonData.CreateObject(new[] {
                    Field("code", diagnostic.Code), Field("message", diagnostic.Message), Field("location", diagnostic.Location ?? string.Empty), Field("loss", diagnostic.LossKind.ToString())
                })).ToArray()))
            }));
            using var output = new MemoryStream();
            using (ArchiveWriter writer = ArchiveWriter.Create(output, ArchiveFormat.Zip, new ZipArchiveWriterOptions())) {
                writer.Add(ArchiveWriteEntry.File(ManifestName, manifest, _created), cancellationToken);
                foreach (ArchiveWriteEntry entry in _entries) writer.Add(entry, cancellationToken);
                writer.Complete(cancellationToken);
            }
            return output.ToArray();
        }
    }
}

/// <summary>One profile in a backup.</summary>
public sealed class BrowserBackupProfile {
    internal const string HasBookmarksField = "hasBookmarks";

    private readonly byte[]? _portable;
    private readonly IReadOnlyList<KeyValuePair<string, byte[]>> _originals;
    private readonly SavedHistory? _history;

    private BrowserBackupProfile(BrowserKind browser, string? version, string name, string folder, int count, byte[]? portable, IReadOnlyList<KeyValuePair<string, byte[]>> originals, SavedHistory? history) =>
        (Browser, BrowserVersion, Name, FolderName, BookmarkCount, _portable, _originals, _history) = (browser, version, name, folder, count, portable, originals, history);

    /// <summary>The browser the profile belonged to.</summary>
    public BrowserKind Browser { get; }

    /// <summary>Version of that browser, or null when unknown.</summary>
    public string? BrowserVersion { get; }

    /// <summary>The profile's name.</summary>
    public string Name { get; }

    /// <summary>Name of the profile's folder, without the path to it.</summary>
    public string FolderName { get; }

    /// <summary>
    /// Whether the backup holds the profile's bookmarks. It is false when only the history was saved, because the bookmarks
    /// couldn't be read or the browser had no file for them yet. For an empty set that was read it is true.
    /// </summary>
    public bool HasBookmarks => _portable != null;

    /// <summary>Number of bookmarks, or 0 when <see cref="HasBookmarks"/> is false.</summary>
    public int BookmarkCount { get; }

    /// <summary>Whether the backup holds the profile's history.</summary>
    public bool HasHistory => _history != null;

    /// <summary>Opens the profile's history. It can be read and exported, but not put back into a browser.</summary>
    /// <param name="options">Filters, or null for everything the backup has.</param>
    /// <exception cref="InvalidOperationException">The backup was made without history.</exception>
    public BrowserHistory LoadHistory(BrowserHistoryLoadOptions? options = null) =>
        new(Browser, _history ?? throw new InvalidOperationException("The backup holds no history of this profile."), (options ?? new BrowserHistoryLoadOptions()).Snapshot());

    /// <summary>Reads the profile's bookmarks, from the browser's own files when the backup has them.</summary>
    /// <remarks>Pass the result to <see cref="BrowserProfile.PlanRestore"/> of any profile, also of another browser.</remarks>
    /// <param name="options">Limits and report callback, or null for the defaults. The format is the backup's own.</param>
    /// <param name="cancellationToken">Cancels the load.</param>
    /// <exception cref="InvalidOperationException">The bookmarks couldn't be read when the backup was made.</exception>
    public BrowserBookmarks LoadBookmarks(BrowserBookmarksLoadOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.LoadDocument(BrowserBookmarks.LimitOwner, options?.OnReport, () => {
            byte[] portable = _portable ?? throw new InvalidOperationException("The backup doesn't hold this profile's bookmarks, because they couldn't be read when it was made. Its diagnostics say why.");
            BrowserBookmarksLoadOptions settings = (options ?? new BrowserBookmarksLoadOptions()).Snapshot();
            settings.Format = null;
            BrowserBookmarks? bookmarks = null;
            var count = new BookmarkCount();
            foreach (byte[] content in _originals.Count > 0 ? _originals.Select(static original => original.Value) : new[] { portable }) {
                if (content.LongLength > settings.MaxInputBytes) {
                    throw new OfficeLimitExceededException(BrowserBookmarks.LimitOwner, nameof(BrowserBookmarksLoadOptions.MaxInputBytes), settings.MaxInputBytes, content.LongLength);
                }
                BrowserBookmarks read = BookmarkReader.Read(content, settings, cancellationToken, count);
                if (bookmarks == null) bookmarks = read;
                else {
                    bookmarks.Append(read);
                    bookmarks.LoadDiagnostics.AddRange(read.LoadDiagnostics);
                }
            }
            return bookmarks!;
        }, static bookmarks => bookmarks.LoadDiagnostics);

    internal static BrowserBackupProfile Read(JsonData data, Dictionary<string, byte[]> files, HashSet<string> used) {
        byte[] File(string? path) {
            if (path == null || !files.TryGetValue(path, out byte[]? content)) throw new InvalidDataException("The backup's manifest names a file it doesn't list.");
            return used.Add(path) ? content : throw new InvalidDataException($"The backup's manifest uses '{path}' twice.");
        }
        // Bookmarks that are only missing are damage. Their absence counts when the manifest says so.
        bool hasBookmarks = !(data.TryGetProperty(HasBookmarksField, out JsonData flag) && flag.Kind == JsonDataKind.Boolean && !flag.GetBoolean());
        // A browser this version doesn't know still has readable bookmarks.
        BrowserKind browser = Enum.TryParse(data.Text("browser"), out BrowserKind known) && OfficeRuntimeCompatibility.IsDefined(known) ? known : BrowserKind.Chromium;
        KeyValuePair<string, byte[]>[] originals = BrowserBackup.Items(data, "originals").Select(static path => path.Kind == JsonDataKind.String ? path.GetString() : null)
            .Select(path => new KeyValuePair<string, byte[]>(path ?? string.Empty, File(path))).ToArray();
        return new BrowserBackupProfile(browser, data.Text("browserVersion"), data.Text("name") ?? string.Empty, data.Text("folder") ?? string.Empty,
            (int)Math.Max(0, Math.Min(int.MaxValue, data.Whole("bookmarkCount") ?? 0)), hasBookmarks ? File(data.Text("bookmarks")) : null, originals,
            data.Object("history") is { } history ? new SavedHistory(File(history.Text("visits")), File(history.Text("downloads"))) : null);
    }
}
