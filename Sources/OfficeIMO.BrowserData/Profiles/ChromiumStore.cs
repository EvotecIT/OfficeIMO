namespace OfficeIMO.BrowserData;

/// <summary>Bookmarks of Chrome, Edge, Brave and other Chromium browsers.</summary>
internal sealed class ChromiumStore : BookmarkStore {
    internal const string Bookmarks = "Bookmarks", AccountBookmarks = "AccountBookmarks";
    // Newer versions keep these next to the plain files or instead of them. They are renamed during a restore and never opened.
    internal const string EncryptedBookmarks = "EncryptedBookmarks2", EncryptedAccountBookmarks = "EncryptedAccountBookmarks2";

    private const string ImportStep = "Open the browser's import settings (chrome://settings/importData, or edge://settings/profiles/importBrowsingData in Edge, or File > Import in Vivaldi), choose the bookmarks HTML file, and pick this file.";

    /// <summary>Runs after the last look at the profile and before the file is replaced; tests use it to write to the profile there.</summary>
    internal static readonly AsyncLocal<Action?> ReplaceStartingForTests = new();

    private static readonly HashSet<string> KeptMembers = new(StringComparer.Ordinal) { "checksum", "checksum_sha256", "roots", "version" };

    internal ChromiumStore(BrowserProfile profile) : base(profile) { }

    private protected override string DescribeState(CancellationToken cancellationToken) => ProfileState.Describe(new[] {
        new ProfileFile(Profile.FileIn(Bookmarks), isReadable: true), new ProfileFile(Profile.FileIn(AccountBookmarks), isReadable: true),
        new ProfileFile(Profile.FileIn(EncryptedBookmarks), isReadable: false), new ProfileFile(Profile.FileIn(EncryptedAccountBookmarks), isReadable: false)
    }, cancellationToken);

    private bool Has(string name) => File.Exists(Profile.FileIn(name));

    /// <summary>
    /// The browser writes both files together, so a clear gap means it stopped writing the plain one, or rebuilt the encrypted
    /// one from it after a restore.
    /// </summary>
    private bool IsOutdated(string plain, string encrypted) => Has(encrypted)
        && File.GetLastWriteTimeUtc(Profile.FileIn(encrypted)) - File.GetLastWriteTimeUtc(Profile.FileIn(plain)) > TimeSpan.FromMinutes(5);

    internal override StoredBookmarks Read(BrowserBookmarksLoadOptions options, CancellationToken cancellationToken) {
        options.Format = BrowserBookmarkFormat.ChromiumJson;
        bool local = Has(Bookmarks), account = Has(AccountBookmarks), encrypted = Has(EncryptedBookmarks), encryptedAccount = Has(EncryptedAccountBookmarks);
        if (!local && !account) {
            if (encrypted || encryptedAccount) {
                throw new NotSupportedException(
                    "This browser keeps the profile's bookmarks only in an encrypted file. Export them to HTML in its bookmark manager and load that file.");
            }
            throw new FileNotFoundException("The profile has no bookmarks yet.", Profile.FileIn(Bookmarks));
        }
        StoredBookmarks? stored = null;
        var count = new BookmarkCount();
        if (local) {
            StoredFile file = ReadFile(Profile.FileIn(Bookmarks), options, cancellationToken);
            stored = new StoredBookmarks(BookmarkReader.Read(file.Content, options, cancellationToken, count));
            stored.Originals.Add(Sanitized(file));
            if (IsOutdated(Bookmarks, EncryptedBookmarks))
                stored.Bookmarks.LoadDiagnostics.Add(BookmarkFindings.Diagnostic("The browser's encrypted copy is newer than the bookmarks file, so recent changes may be missing.", OfficeConversionLossKind.None));
        }
        if (account) {
            StoredFile file = ReadFile(Profile.FileIn(AccountBookmarks), options, cancellationToken);
            BrowserBookmarks own = BookmarkReader.Read(file.Content, options, cancellationToken, count);
            if (stored == null) stored = new StoredBookmarks(own);
            else {
                stored.Bookmarks.Append(own);
                stored.Bookmarks.LoadDiagnostics.AddRange(own.LoadDiagnostics);
            }
            stored.Originals.Add(Sanitized(file));
            if (IsOutdated(AccountBookmarks, EncryptedAccountBookmarks))
                stored.Bookmarks.LoadDiagnostics.Add(BookmarkFindings.Diagnostic("The browser's encrypted copy of the account's bookmarks is newer than their file, so recent changes may be missing.", OfficeConversionLossKind.None));
        }
        stored!.IsCurrent = !(encrypted && (!local || IsOutdated(Bookmarks, EncryptedBookmarks)) || encryptedAccount && (!account || IsOutdated(AccountBookmarks, EncryptedAccountBookmarks)));
        if (encrypted && !local) stored.Bookmarks.LoadDiagnostics.Add(BookmarkFindings.Diagnostic("The bookmarks stored on this device are encrypted and not included.", OfficeConversionLossKind.Omission));
        if (encryptedAccount && !account) stored.Bookmarks.LoadDiagnostics.Add(BookmarkFindings.Diagnostic("The signed-in account's own bookmarks are encrypted and not included.", OfficeConversionLossKind.Omission));
        return stored;
    }

    /// <summary>The file without its sync data and any other member this library doesn't know.</summary>
    private static StoredFile Sanitized(StoredFile file) {
        JsonMembers.Member[] members = JsonMembers.Read(BookmarkReader.Json(file.Content)).ToArray();
        if (members.All(static member => KeptMembers.Contains(member.Name))) return file;
        string text = "{" + string.Join(",", members.Where(static member => KeptMembers.Contains(member.Name)).Select(static member => "\n\"" + member.Name + "\": " + member.Text)) + "\n}";
        return new StoredFile(file.Name, new UTF8Encoding(false).GetBytes(text), file.Modified);
    }

    internal override BrowserRestorePlan PlanRestore(BrowserBookmarks source, BrowserRestoreOptions options, CancellationToken cancellationToken) {
        var state = new ProfileState(DescribeState, cancellationToken);
        var diagnostics = new List<OfficeDiagnostic>();
        bool syncs = Has(AccountBookmarks) || Has(EncryptedAccountBookmarks);
        // Replacing an outdated plain file would hide the bookmarks only the encrypted one has.
        if (Has(EncryptedBookmarks) && (!Has(Bookmarks) || IsOutdated(Bookmarks, EncryptedBookmarks))) {
            diagnostics.Add(BookmarkFindings.Diagnostic("The browser keeps this profile's newest bookmarks encrypted, so the restore goes through its own import.", OfficeConversionLossKind.None));
            AddSyncNotice(diagnostics, syncs);
            return PlanHtmlImport(source, options, diagnostics, ImportStep, cancellationToken);
        }

        BrowserBookmarksLoadOptions loading = new BrowserBookmarksLoadOptions { Format = BrowserBookmarkFormat.ChromiumJson }.Snapshot();
        var count = new BookmarkCount();
        StoredFile? file = Has(Bookmarks) ? ReadFile(Profile.FileIn(Bookmarks), loading, cancellationToken) : null;
        BrowserBookmarks target = file == null ? BrowserBookmarks.Create()
            : OfficeInvalidFile.Read(BrowserBookmarks.LimitOwner, () => BookmarkReader.Read(file.Content, loading, cancellationToken, count));
        AddSyncNotice(diagnostics, syncs || target.HasSyncData);
        IReadOnlyList<BrowserBookmark>? account = null;
        // An outdated file may still hold what the user deleted since, so it's no reason to leave a bookmark out.
        if (options.Mode == BrowserRestoreMode.Merge && (IsOutdated(AccountBookmarks, EncryptedAccountBookmarks) || !Has(AccountBookmarks) && Has(EncryptedAccountBookmarks))) {
            diagnostics.Add(BookmarkFindings.Diagnostic("The account's current bookmarks are encrypted, so those it already has can end up twice.", OfficeConversionLossKind.None));
        } else if (Has(AccountBookmarks)) {
            StoredFile own = ReadFile(Profile.FileIn(AccountBookmarks), loading, cancellationToken);
            account = OfficeInvalidFile.Read(BrowserBookmarks.LimitOwner, () => BookmarkReader.Read(own.Content, loading, cancellationToken, count)).GetBookmarks();
            if (options.Mode == BrowserRestoreMode.Replace)
                diagnostics.Add(BookmarkFindings.Diagnostic("Bookmarks the browser keeps for the signed-in account stay as they are.", OfficeConversionLossKind.None));
        }
        // What was read above must be what the state describes.
        state.ThrowIfChanged(cancellationToken);

        var findings = new BookmarkFindings();
        BookmarkWriter.AddExtraRootLoss(source, findings);
        FormatLosses.ReportKeptRoots(source, target, new[] { source.Menu, source.ReadingList }.Where(static root => root.Children.Count > 0).ToArray(), findings);
        BrowserBookmarks adapted = ChromiumBookmarkWriter.Adapt(source, findings);
        BrowserBookmarkChanges changes = options.Mode == BrowserRestoreMode.Merge ? target.Merge(adapted, account) : target.ReplaceWith(adapted);
        if (changes.Removed.Count > 0 && !target.Nodes().Any())
            AddEmptyNotice(diagnostics, $"The restore removes everything the profile has: {changes.Removed.Count.ToString(CultureInfo.InvariantCulture)} bookmarks, folders and separators.");
        byte[] bytes = ChromiumBookmarkWriter.Write(target, findings, cancellationToken);
        FormatLosses.Chromium.AddItems(source.Nodes().Where(static node => node is BrowserBookmarkSeparator).Concat(target.Nodes()), findings);
        diagnostics.AddRange(findings.Diagnostics);
        long items = target.Nodes().LongCount();
        return new BrowserRestorePlan(Profile, BrowserRestoreMethod.WriteProfile, changes, diagnostics, token => {
            ThrowIfRefused(options, diagnostics);
            OfficeOutputBytes.Check(bytes, options);
            state.ThrowIfChanged(token);
            if (options.Mode == BrowserRestoreMode.Merge && changes.Added.Count == 0)
                return new BrowserRestoreReport(BrowserRestoreMethod.WriteProfile, null, 0, diagnostics, Array.Empty<string>(), NothingToDo(changes));
            IReadOnlyList<string> kept = Replace(file, state, bytes, token);
            return new BrowserRestoreReport(BrowserRestoreMethod.WriteProfile, Profile.FileIn(Bookmarks), items, diagnostics, kept, "Start the browser and check the bookmarks.");
        });
    }

    private IReadOnlyList<string> Replace(StoredFile? planned, ProfileState state, byte[] bytes, CancellationToken cancellationToken) {
        string path = Profile.FileIn(Bookmarks), encrypted = Profile.FileIn(EncryptedBookmarks);
        ThrowIfInUse();
        cancellationToken.ThrowIfCancellationRequested();

        // Two restores can fall into one millisecond.
        DateTime time = DateTime.UtcNow;
        string stamp;
        do {
            stamp = ".officeimo-" + time.ToString("yyyyMMdd'T'HHmmssfff", CultureInfo.InvariantCulture);
            time = time.AddMilliseconds(1);
        } while (File.Exists(path + stamp) || File.Exists(encrypted + stamp));
        string? copy = planned == null ? null : path + stamp, moved = File.Exists(encrypted) ? encrypted + stamp : null;
        bool isCopied = false, isMoved = false, isStarted = false;
        try {
            if (copy != null) {
                WritePrivate(copy, Sanitized(planned!).Content, OfficeFileConflictPolicy.Fail, CancellationToken.None);
                isCopied = true;
            }
            ThrowIfInUse();
            state.ThrowIfChanged(CancellationToken.None);
            // A browser that finds its encrypted copy prefers it and would ignore the restored file. Without it, the plain file counts.
            if (moved != null) {
                File.Move(encrypted, moved);
                isMoved = true;
            }
            isStarted = true;
            ReplaceStartingForTests.Value?.Invoke();
            if (planned == null) WritePrivate(path, bytes, OfficeFileConflictPolicy.Fail, CancellationToken.None);
            else if (!ReplaceIfUnchanged(path, planned.Content, bytes) && !Holds(path, planned.Content)) throw ProfileState.Changed();
            if (!Holds(path, bytes)) throw new IOException("The restored bookmarks file doesn't hold what was written.");
        } catch (Exception exception) {
            try {
                if (isMoved) {
                    File.Move(moved!, encrypted);
                    isMoved = false;
                }
                // Only what this restore wrote is undone. Anything else in the file is newer than the plan and stays.
                if (isStarted && planned == null) {
                    if (Holds(path, bytes)) File.Delete(path);
                } else if (isStarted && !File.Exists(path)) {
                    WritePrivate(path, planned!.Content, OfficeFileConflictPolicy.Fail, CancellationToken.None);
                } else if (isStarted && Holds(path, bytes)) {
                    ReplaceIfUnchanged(path, bytes, planned!.Content);
                }
                if (isCopied) File.Delete(copy!);
            } catch (Exception undo) when (undo is IOException or UnauthorizedAccessException) {
                throw new IOException("The restore failed and the previous bookmarks couldn't be put back. "
                    + (isCopied ? $"They are kept in '{copy}'" : planned == null ? "The profile had none before" : "No copy of them was made") + (isMoved ? $"; rename '{moved}' back to '{EncryptedBookmarks}'." : "."),
                    new AggregateException(exception, undo));
            }
            throw;
        }
        return new[] { copy, moved }.OfType<string>().ToArray();
    }

    private static bool Holds(string path, byte[] content) => File.Exists(path) && File.ReadAllBytes(path).SequenceEqual(content);

    /// <summary>Swaps the file in one step. When the replaced file turns out to be another one, it is put back.</summary>
    private static bool ReplaceIfUnchanged(string path, byte[] expected, byte[] bytes) {
        string staged = OfficeFileCommit.StageAllBytesWithCancellation(path, bytes, CancellationToken.None);
        try {
            return OfficeFileCommit.TryCommitTemporaryFileAtomicallyIfDestinationUnchanged(staged, path, replaced => Holds(replaced, expected), installed => Holds(installed, bytes));
        } finally {
            OfficeFileCommit.DeleteIfExists(staged);
        }
    }

    private void ThrowIfInUse() {
        // The browser locks its data folder, which is the profile's parent, or the profile itself in Opera.
        foreach (string folder in new[] { Path.GetDirectoryName(Profile.Path), Profile.Path }.OfType<string>()) {
            if (IsLocked(Path.Combine(folder, "lockfile")) || HasRunningOwner(folder)) {
                throw new InvalidOperationException(
                    $"The browser is using the profile '{Profile.Name}'. Close all its windows, and its background apps in the system tray, and try again.");
            }
        }
    }

    // On Windows the browser holds this file open; one left by a crash opens fine.
    private static bool IsLocked(string path) {
        try {
            using var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.None);
            return false;
        } catch (Exception exception) when (exception is FileNotFoundException or DirectoryNotFoundException) {
            return false;
        } catch (Exception exception) when (exception is IOException or UnauthorizedAccessException) {
            return true;
        }
    }

    // On Linux and macOS it makes a link to "host-process" instead. The link has no target, so only a listing finds it.
    private static bool HasRunningOwner(string folder) {
        if (OfficeRuntimeCompatibility.IsWindows || !Directory.EnumerateFileSystemEntries(folder, "SingletonLock").Any()) return false;
#if NET8_0_OR_GREATER
        string? owner = new FileInfo(Path.Combine(folder, "SingletonLock")).LinkTarget;
        int dash = owner?.LastIndexOf('-') ?? -1;
        if (dash > 0 && owner!.Substring(0, dash) == Environment.MachineName && int.TryParse(owner.Substring(dash + 1), NumberStyles.None, CultureInfo.InvariantCulture, out int id)) {
            try {
                using var process = System.Diagnostics.Process.GetProcessById(id);
                return true;
            } catch (ArgumentException) {
                return false;
            }
        }
#endif
        return true;
    }
}
