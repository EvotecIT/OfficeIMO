using OfficeIMO.Core.Internal;
using OfficeIMO.Email;

namespace OfficeIMO.Email.Store;

public sealed partial class EmailStore {
    private const string MboxFolderSuffix = ".mbox";
    private const string MboxFolderFileName = "mbox";

    /// <summary>
    /// Exports the store as one mbox file per folder, in nested <c>Name.mbox/mbox</c> directories that keep the folder tree and
    /// can be opened again as a mailbox directory. <see cref="SaveAsMbox(string, EmailStoreMboxExportOptions?, CancellationToken)"/> writes one file instead.
    /// </summary>
    /// <param name="destinationDirectory">Directory to create, which must not exist yet or must be empty.</param>
    /// <param name="options">Bounds and loss policy, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the export and removes the staged output.</param>
    /// <remarks>
    /// Every folder except search folders is exported and messages are read one at a time. The output is staged next to the
    /// destination and moved into place only when the loss policy accepts the whole result, so a failed or canceled export leaves
    /// nothing behind. The source store is never modified.
    /// </remarks>
    public EmailStoreMailboxConversionReport SaveAsMboxTree(string destinationDirectory, EmailStoreMailboxConversionOptions? options = null,
        CancellationToken cancellationToken = default) =>
        ConvertMailbox(destinationDirectory, EmailStoreMailboxFormat.Mbox, options, cancellationToken);

    /// <summary>
    /// Exports the store as Maildir folders (<c>cur</c>, <c>new</c>, <c>tmp</c>) that follow its folder tree, as one unit into a
    /// new directory. <see cref="SaveAsMailDirectory(string, EmailStoreNativeDirectoryExportOptions, CancellationToken)"/> adds selected messages to a directory one by one instead.
    /// </summary>
    /// <param name="destinationDirectory">Directory to create, which must not exist yet or must be empty.</param>
    /// <param name="options">Bounds and loss policy, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the export and removes the staged output.</param>
    /// <remarks>
    /// Every folder except search folders is exported and messages are read one at a time. The output is staged next to the
    /// destination and moved into place only when the loss policy accepts the whole result, so a failed or canceled export leaves
    /// nothing behind. The source store is never modified.
    /// </remarks>
    public EmailStoreMailboxConversionReport SaveAsMaildirTree(string destinationDirectory, EmailStoreMailboxConversionOptions? options = null,
        CancellationToken cancellationToken = default) =>
        ConvertMailbox(destinationDirectory, EmailStoreMailboxFormat.Maildir, options, cancellationToken);

    /// <summary>
    /// Exports the store as one Zimbra TGZ archive for Zimbra's import: a directory per folder with messages as EML, contacts as
    /// vCard and appointments and tasks as iCalendar files. The read state and the received time, in whole seconds, travel in the
    /// archive members. Tags and other message flags have no place in an archive that Zimbra did not write itself and are
    /// reported as a loss.
    /// </summary>
    /// <param name="path">Archive file to create, which must not exist yet.</param>
    /// <param name="options">Bounds and loss policy, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the export and removes the staged output.</param>
    /// <remarks>
    /// Every folder except search folders is exported and messages are read one at a time. The output is staged next to the
    /// destination and moved into place only when the loss policy accepts the whole result, so a failed or canceled export leaves
    /// nothing behind. The source store is never modified.
    /// </remarks>
    public EmailStoreMailboxConversionReport SaveAsZimbraArchive(string path, EmailStoreMailboxConversionOptions? options = null,
        CancellationToken cancellationToken = default) =>
        ConvertMailbox(path, EmailStoreMailboxFormat.ZimbraTgz, options, cancellationToken);

    private EmailStoreMailboxConversionReport ConvertMailbox(string destinationDirectory,
        EmailStoreMailboxFormat format, EmailStoreMailboxConversionOptions? options,
        CancellationToken cancellationToken) {
        ArgumentException.ThrowIfNullOrWhiteSpace(destinationDirectory);
        ThrowIfDisposed();
        EmailStoreMailboxConversionOptions effective = EmailStoreMailboxConversionOptions.Snapshot(options);
        string destination = TrimTrailingSeparators(Path.GetFullPath(destinationDirectory));
        ThrowIfStoreSourceDestination(destination, "Mailbox conversion");
        var diagnostics = new List<EmailDiagnostic>();
        var folders = new List<EmailStoreMailboxConversionFolder>();
        bool truncated = false;

        bool writesFile = format == EmailStoreMailboxFormat.ZimbraTgz;
        if (writesFile && (File.Exists(destination) || Directory.Exists(destination))) {
            throw new IOException(string.Concat("Destination '", destination,
                "' already exists. Mailbox conversion never replaces existing content."));
        }
        if (File.Exists(destination) ||
            Directory.Exists(destination) && Directory.EnumerateFileSystemEntries(destination).Any()) {
            throw new IOException(string.Concat("Destination '", destination,
                "' already exists and is not an empty directory. Mailbox conversion never merges into or replaces existing content."));
        }

        string parent = Path.GetDirectoryName(destination) ?? Path.GetFullPath(".");
        Directory.CreateDirectory(parent);
        string staging = Path.Combine(parent, string.Concat(".", Path.GetFileName(destination),
            ".officeimo-staging-", Guid.NewGuid().ToString("N")));
        bool committed = false;
        string? refusal = null;
        var budget = new EmailStoreExportBudget(effective.MaxOutputBytes);
        try {
            if (!writesFile) Directory.CreateDirectory(staging);
            // One source validation at each end of the scan instead of one per message. Disposing the scope
            // validates the source again, so a source that changed during conversion is never published.
            using (BeginItemStream(cancellationToken)) {
                truncated = format switch {
                    EmailStoreMailboxFormat.Mbox => ConvertToMboxTree(staging, destination, effective, budget, folders, cancellationToken),
                    EmailStoreMailboxFormat.ZimbraTgz => ConvertToZimbraArchive(staging, destination, effective, budget, folders, cancellationToken),
                    _ => ConvertToMaildirTree(staging, destination, effective, budget, folders, diagnostics, cancellationToken)
                };
            }
            budget.ThrowIfExceeded();

            IReadOnlyList<EmailDiagnostic> candidateDiagnostics = Diagnostics.Concat(diagnostics).ToArray();
            bool hasLoss = EmailStoreMailboxConversionReport.Project(candidateDiagnostics, folders, truncated,
                destination).Any(static diagnostic => diagnostic.LossKind != OfficeConversionLossKind.None);
            int written = folders.Sum(static folder => folder.SucceededCount);
            int failed = folders.Sum(static folder => folder.FailedCount);
            IEnumerable<EmailDiagnostic> reported = folders.SelectMany(static folder => folder.Diagnostics).Concat(candidateDiagnostics);
            if (effective.LossPolicy == OfficeLossPolicy.Fail && hasLoss) {
                refusal = EmailStoreFidelityProjection.BlockedMessage("Mailbox conversion", reported);
                diagnostics.Add(EmailDiagnostic.ForStore("EMAIL_STORE_MAILBOX_CONVERSION_LOSS_BLOCKED",
                    "The staged mailbox reported a loss and was discarded because LossPolicy is Fail.",
                    OfficeDiagnosticSeverity.Error, destination));
            } else if (written == 0 && failed > 0) {
                refusal = EmailStoreFidelityProjection.NothingWrittenMessage(reported);
                diagnostics.Add(EmailDiagnostic.ForStore("EMAIL_STORE_EXPORT_NO_ITEMS_WRITTEN",
                    "Every selected message failed, so no mailbox was committed.",
                    OfficeDiagnosticSeverity.Error, destination));
            } else {
                // The last progress callback can still cancel.
                cancellationToken.ThrowIfCancellationRequested();
                if (writesFile) {
                    OfficeFileCommit.CommitTemporaryFile(staging, destination, OfficeFileCommit.ConflictPolicy.FailIfExists);
                } else {
                    if (Directory.Exists(destination)) Directory.Delete(destination);
                    OfficeFileCommit.MoveDirectory(staging, destination);
                }
                committed = true;
                effective.Progress?.Report(new OfficeProgress(OfficeProgressStage.Completed, written + failed, written + failed,
                    destinationPath: destination, completedBytes: folders.Sum(static folder => folder.BytesWritten)));
            }
        } finally {
            if (!committed && (Directory.Exists(staging) || File.Exists(staging))) {
                try {
                    if (writesFile) File.Delete(staging);
                    else Directory.Delete(staging, recursive: true);
                } catch (Exception exception) when (exception is IOException || exception is UnauthorizedAccessException) {
                    diagnostics.Add(EmailDiagnostic.ForStore("EMAIL_STORE_EXPORT_TEMP_CLEANUP_FAILED",
                        exception.Message, OfficeDiagnosticSeverity.Warning, staging));
                }
            }
        }

        var report = new EmailStoreMailboxConversionReport(Format, destination, committed, truncated,
            effective.LossPolicy, folders, Diagnostics.Concat(diagnostics).ToArray());
        return refusal == null ? report : throw new OfficeConversionException(refusal, report);
    }

    private bool ConvertToMboxTree(string staging, string destination,
        EmailStoreMailboxConversionOptions options, EmailStoreExportBudget budget, List<EmailStoreMailboxConversionFolder> results,
        CancellationToken cancellationToken) {
        IReadOnlyList<EmailStoreFolderInfo> sourceFolders = Folders;
        var byId = sourceFolders.ToDictionary(static folder => folder.Id.Value, StringComparer.Ordinal);
        var directories = new Dictionary<string, string>(StringComparer.Ordinal);
        var usedNames = new Dictionary<string, HashSet<string>>(StringComparer.Ordinal);
        int remaining = options.MaxItems;
        int attempted = 0;
        EmailStoreMboxExportOptions folderOptions = EmailStoreMboxExportOptions.Snapshot(new EmailStoreMboxExportOptions {
            LossPolicy = options.LossPolicy,
            FileConflict = OfficeFileConflictPolicy.Fail,
            ContinueOnError = options.ContinueOnError,
            Variant = options.MboxVariant,
            MessageOptions = options.CreateMessageOptions()
        });
        bool truncated = false;
        foreach (EmailStoreFolderInfo folder in sourceFolders) {
            cancellationToken.ThrowIfCancellationRequested();
            if (folder.IsSearchFolder) continue;
            string folderDirectory = GetMboxFolderDirectory(folder, staging, byId, directories, usedNames);
            string stagedFile = Path.Combine(folderDirectory, MboxFolderFileName);
            string finalFile = string.Concat(destination, stagedFile.Substring(staging.Length));
            string folderName = Path.GetFileName(folderDirectory);
            EmailDiagnostic? rename = EmailStoreExportPathBuilder.DescribeRenamedFolder(folder.Name,
                folderName.Substring(0, folderName.Length - MboxFolderSuffix.Length), Path.GetDirectoryName(finalFile)!);
            EmailDiagnostic[] renamed = rename == null ? Array.Empty<EmailDiagnostic>() : new[] { rename };
            if (remaining == 0) {
                // The item bound, or a failure with ContinueOnError off, stopped conversion. Later folders keep
                // their place in the tree and their messages count as not attempted.
                truncated |= (folder.ItemCount ?? 1) > 0;
                Directory.CreateDirectory(folderDirectory);
                File.WriteAllBytes(stagedFile, Array.Empty<byte>());
                results.Add(new EmailStoreMailboxConversionFolder(folder.Id.Value, folder.ParentId?.Value, folder.Name,
                    finalFile, 0, 0, 0, renamed));
                continue;
            }
            folderOptions.Selection.FolderId = folder.Id;
            folderOptions.Selection.MaxItems = remaining;
            // The conversion decides about loss once, over all folders, so a folder keeps its messages and diagnostics here.
            int attemptedBefore = attempted;
            EmailStoreMboxExportReport report = SaveAsMbox(stagedFile, folderOptions, budget, throwOnFailure: false, cancellationToken,
                count => budget.ReportItem(options, attemptedBefore + count, destination));
            remaining -= report.Entries.Count;
            if (budget.Exceeded) remaining = 0;
            attempted += report.Entries.Count;
            truncated |= report.WasTruncated;
            // A folder whose mbox file was not published wrote nothing, whatever its entries say.
            bool published = report.DestinationPath != null;
            if (!published) {
                Directory.CreateDirectory(folderDirectory);
                if (!File.Exists(stagedFile)) File.WriteAllBytes(stagedFile, Array.Empty<byte>());
            }
            results.Add(new EmailStoreMailboxConversionFolder(folder.Id.Value, folder.ParentId?.Value, folder.Name, finalFile,
                published ? report.SucceededCount : 0,
                published ? report.FailedCount : report.Entries.Count,
                published ? report.BytesWritten : 0,
                CollectFolderDiagnostics(renamed.Concat(report.NativeDiagnostics),
                    report.Entries.SelectMany(static entry => entry.Diagnostics), staging, destination)));
            if (!options.ContinueOnError && (!published || report.FailedCount > 0)) {
                truncated |= folder.ItemCount == null || report.Entries.Count < folder.ItemCount.Value;
                remaining = 0;
            }
        }
        return truncated;
    }

    private string GetMboxFolderDirectory(EmailStoreFolderInfo folder, string staging,
        IReadOnlyDictionary<string, EmailStoreFolderInfo> byId, IDictionary<string, string> directories,
        IDictionary<string, HashSet<string>> usedNames) {
        if (directories.TryGetValue(folder.Id.Value, out string? existing)) return existing;
        var chain = new Stack<EmailStoreFolderInfo>();
        var visited = new HashSet<string>(StringComparer.Ordinal);
        EmailStoreFolderInfo? current = folder;
        string basePath = staging;
        while (current != null) {
            if (directories.TryGetValue(current.Id.Value, out string? known)) { basePath = known; break; }
            if (!visited.Add(current.Id.Value)) break;
            chain.Push(current);
            current = current.ParentId is { } parentId && byId.TryGetValue(parentId.Value, out EmailStoreFolderInfo? next)
                ? next : null;
        }
        while (chain.Count > 0) {
            EmailStoreFolderInfo item = chain.Pop();
            if (!usedNames.TryGetValue(basePath, out HashSet<string>? names)) {
                names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                usedNames.Add(basePath, names);
            }
            int nameBytes = EmailStoreExportPathBuilder.MaximumPortableComponentBytes -
                EmailStoreExportPathBuilder.AtomicTemporarySuffixBytes - 16;
            string name = EmailStoreExportPathBuilder.GetFolderSegment(item.Name, nameBytes);
            string candidate = name;
            // Composed and decomposed forms of one name are the same directory on macOS.
            for (int suffix = 2; !names.Add(candidate.Normalize(NormalizationForm.FormC)); suffix++) {
                candidate = string.Concat(name, "-", suffix.ToString(CultureInfo.InvariantCulture));
            }
            basePath = Path.Combine(basePath, candidate + MboxFolderSuffix);
            directories[item.Id.Value] = basePath;
        }
        return basePath;
    }

    private bool ConvertToMaildirTree(string staging, string destination,
        EmailStoreMailboxConversionOptions options, EmailStoreExportBudget budget, List<EmailStoreMailboxConversionFolder> results,
        List<EmailDiagnostic> diagnostics, CancellationToken cancellationToken) {
        EmailStoreExportReport report = SaveAsMailDirectory(staging, EmailStoreNativeDirectoryExportOptions.Snapshot(new EmailStoreNativeDirectoryExportOptions {
            LossPolicy = options.LossPolicy,
            FileConflict = OfficeFileConflictPolicy.Fail,
            MaxOutputBytes = options.MaxOutputBytes,
            Progress = options.Progress,
            Selection = { MaxItems = options.MaxItems },
            Output = { ContinueOnError = options.ContinueOnError, WriteManifest = options.WriteMaildirManifest },
            MessageOptions = options.CreateMessageOptions(),
            SkipSearchFolders = true
        }), budget, cancellationToken);
        diagnostics.AddRange(CollectFolderDiagnostics(report.NativeDiagnostics, Array.Empty<EmailDiagnostic>(),
            staging, destination));
        bool truncated = report.WasTruncated;
        if (!options.ContinueOnError && report.Entries.Any(static entry => !entry.Succeeded)) {
            // The export stopped at the first failure; messages after it were never attempted.
            int? expected = 0;
            foreach (EmailStoreFolderInfo folder in Folders) {
                if (!folder.IsSearchFolder) expected += folder.ItemCount;
            }
            truncated |= expected == null || report.Entries.Count < expected.Value;
        }
        var paths = new EmailStoreExportPathBuilder(staging, Folders, preserveHierarchy: true);
        var entriesByFolder = report.Entries.GroupBy(static entry => entry.Reference.FolderId.Value, StringComparer.Ordinal)
            .ToDictionary(static group => group.Key, static group => group.ToArray(), StringComparer.Ordinal);
        foreach (EmailStoreFolderInfo folder in Folders) {
            cancellationToken.ThrowIfCancellationRequested();
            if (folder.IsSearchFolder) continue;
            string stagedFolder = paths.GetFolderPath(folder.Id.Value);
            // Keep empty folders: a Maildir folder exists once it has cur, new and tmp.
            Directory.CreateDirectory(Path.Combine(stagedFolder, "cur"));
            Directory.CreateDirectory(Path.Combine(stagedFolder, "new"));
            Directory.CreateDirectory(Path.Combine(stagedFolder, "tmp"));
            entriesByFolder.TryGetValue(folder.Id.Value, out EmailStoreExportEntry[]? entries);
            entries ??= Array.Empty<EmailStoreExportEntry>();
            results.Add(new EmailStoreMailboxConversionFolder(folder.Id.Value, folder.ParentId?.Value, folder.Name,
                string.Concat(destination, stagedFolder.Substring(staging.Length)),
                entries.Count(static entry => entry.Succeeded), entries.Count(static entry => !entry.Succeeded),
                entries.Sum(static entry => entry.BytesWritten),
                entries.SelectMany(static entry => entry.Diagnostics)
                    .Select(diagnostic => RebaseDiagnostic(diagnostic, staging, destination)).ToArray()));
        }
        return truncated;
    }

    private IReadOnlyList<EmailDiagnostic> CollectFolderDiagnostics(
        IEnumerable<EmailDiagnostic> reportDiagnostics, IEnumerable<EmailDiagnostic> itemDiagnostics,
        string staging, string destination) {
        // Export reports repeat the session diagnostics; the conversion report lists those once.
        var session = new HashSet<EmailDiagnostic>(Diagnostics);
        return reportDiagnostics.Where(diagnostic => !session.Contains(diagnostic))
            .Concat(itemDiagnostics)
            .Select(diagnostic => RebaseDiagnostic(diagnostic, staging, destination)).ToArray();
    }

    private static EmailDiagnostic RebaseDiagnostic(EmailDiagnostic diagnostic, string staging,
        string destination) {
        if (diagnostic.Location == null ||
            !diagnostic.Location.StartsWith(staging, StringComparison.Ordinal)) return diagnostic;
        return diagnostic.At(string.Concat(destination, diagnostic.Location.Substring(staging.Length)));
    }

    private static string TrimTrailingSeparators(string path) {
        string root = Path.GetPathRoot(path) ?? string.Empty;
        while (path.Length > root.Length &&
               (path[path.Length - 1] == Path.DirectorySeparatorChar ||
                path[path.Length - 1] == Path.AltDirectorySeparatorChar)) {
            path = path.Substring(0, path.Length - 1);
        }
        return path;
    }
}
