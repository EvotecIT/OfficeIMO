using OfficeIMO.Core.Internal;
using OfficeIMO.Email;

namespace OfficeIMO.Email.Store;

public sealed partial class EmailStoreSession {
    private const string MboxFolderSuffix = ".mbox";
    private const string MboxFolderFileName = "mbox";

    /// <summary>
    /// Converts every folder of this store into an mbox tree, a Maildir tree or one Zimbra TGZ archive. Messages stream
    /// one at a time into staged output next to the destination, which is moved into place only when the loss policy
    /// accepts the result. The source store is never modified.
    /// </summary>
    /// <param name="destinationDirectory">Directory to create, which must not exist yet or must be empty. For
    /// <see cref="EmailStoreMailboxFormat.ZimbraTgz"/>, the archive file to create, which must not exist yet.</param>
    /// <param name="format">Destination layout.</param>
    /// <param name="options">Bounds and loss policy.</param>
    /// <param name="cancellationToken">Cancels the conversion and removes the staged output.</param>
    public EmailStoreMailboxConversionReport ConvertMailbox(string destinationDirectory,
        EmailStoreMailboxFormat format, EmailStoreMailboxConversionOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(destinationDirectory);
        if (!Enum.IsDefined(typeof(EmailStoreMailboxFormat), format)) {
            throw new ArgumentOutOfRangeException(nameof(format));
        }
        ThrowIfDisposed();
        EmailStoreMailboxConversionOptions effective = EmailStoreMailboxConversionOptions.Snapshot(options);
        string destination = TrimTrailingSeparators(Path.GetFullPath(destinationDirectory));
        ThrowIfStoreSourceDestination(destination, "Mailbox conversion");
        var diagnostics = new List<EmailStoreDiagnostic>();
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
            using (BeginBulkRead(cancellationToken)) {
                truncated = format switch {
                    EmailStoreMailboxFormat.Mbox => ConvertToMboxTree(staging, destination, effective, budget, folders, cancellationToken),
                    EmailStoreMailboxFormat.ZimbraTgz => ConvertToZimbraArchive(staging, destination, effective, budget, folders, cancellationToken),
                    _ => ConvertToMaildirTree(staging, destination, effective, budget, folders, diagnostics, cancellationToken)
                };
            }
            budget.ThrowIfExceeded();

            IReadOnlyList<EmailStoreDiagnostic> candidateDiagnostics = Diagnostics.Concat(diagnostics).ToArray();
            bool hasLoss = EmailStoreMailboxConversionReport.Project(candidateDiagnostics, folders, truncated,
                destination).Any(static diagnostic => diagnostic.LossKind != OfficeConversionLossKind.None);
            int written = folders.Sum(static folder => folder.SucceededCount);
            int failed = folders.Sum(static folder => folder.FailedCount);
            IEnumerable<EmailStoreDiagnostic> reported = folders.SelectMany(static folder => folder.Diagnostics).Concat(candidateDiagnostics);
            if (effective.LossPolicy == OfficeLossPolicy.Fail && hasLoss) {
                refusal = EmailStoreFidelityProjection.BlockedMessage("Mailbox conversion", reported);
                diagnostics.Add(new EmailStoreDiagnostic("EMAIL_STORE_MAILBOX_CONVERSION_LOSS_BLOCKED",
                    "The staged mailbox reported a loss and was discarded because LossPolicy is Fail.",
                    OfficeDiagnosticSeverity.Error, destination));
            } else if (written == 0 && failed > 0) {
                refusal = EmailStoreFidelityProjection.NothingWrittenMessage(reported);
                diagnostics.Add(new EmailStoreDiagnostic("EMAIL_STORE_EXPORT_NO_ITEMS_WRITTEN",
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
                    diagnostics.Add(new EmailStoreDiagnostic("EMAIL_STORE_EXPORT_TEMP_CLEANUP_FAILED",
                        exception.Message, OfficeDiagnosticSeverity.Warning, staging));
                }
            }
        }

        var report = new EmailStoreMailboxConversionReport(Format, format, destination, committed, truncated,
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
            if (remaining == 0) {
                // The item bound, or a failure with ContinueOnError off, stopped conversion. Later folders keep
                // their place in the tree and their messages count as not attempted.
                truncated |= (folder.ItemCount ?? 1) > 0;
                Directory.CreateDirectory(folderDirectory);
                File.WriteAllBytes(stagedFile, Array.Empty<byte>());
                results.Add(new EmailStoreMailboxConversionFolder(folder.Id.Value, folder.ParentId?.Value, folder.Name,
                    finalFile, 0, 0, 0, Array.Empty<EmailStoreDiagnostic>()));
                continue;
            }
            folderOptions.Selection.FolderId = folder.Id;
            folderOptions.Selection.MaxItems = remaining;
            // The conversion decides about loss once, over all folders, so a folder keeps its messages and diagnostics here.
            EmailStoreMboxExportReport report = SaveAsMbox(stagedFile, folderOptions, budget, throwOnFailure: false, cancellationToken);
            remaining -= report.Entries.Count;
            if (budget.Exceeded) remaining = 0;
            attempted += report.Entries.Count;
            budget.ReportItem(options, attempted, destination);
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
                CollectFolderDiagnostics(report.NativeDiagnostics,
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
            string name = EscapeDeviceName(
                EmailStoreExportPathBuilder.SanitizeSegmentByUtf8Bytes(item.Name, 80, nameBytes, "folder"));
            string candidate = name;
            for (int suffix = 2; !names.Add(candidate); suffix++) {
                candidate = string.Concat(name, "-", suffix.ToString(CultureInfo.InvariantCulture));
            }
            basePath = Path.Combine(basePath, candidate + MboxFolderSuffix);
            directories[item.Id.Value] = basePath;
        }
        return basePath;
    }

    /// <summary>
    /// Windows reserves device names such as CON, AUX, NUL, COM1 and LPT1 whatever extension follows, so
    /// <c>Aux.mbox</c> cannot be created there. Such names get a leading underscore on every platform, keeping the
    /// tree portable.
    /// </summary>
    internal static string EscapeDeviceName(string name) {
        int dot = name.IndexOf('.');
        string stem = (dot < 0 ? name : name.Substring(0, dot)).TrimEnd(' ');
        bool reserved = stem.Length == 3
            ? stem.Equals("CON", StringComparison.OrdinalIgnoreCase) || stem.Equals("PRN", StringComparison.OrdinalIgnoreCase) ||
              stem.Equals("AUX", StringComparison.OrdinalIgnoreCase) || stem.Equals("NUL", StringComparison.OrdinalIgnoreCase)
            : stem.Length == 4 &&
              (stem.StartsWith("COM", StringComparison.OrdinalIgnoreCase) || stem.StartsWith("LPT", StringComparison.OrdinalIgnoreCase)) &&
              stem[3] >= '0' && stem[3] <= '9';
        return reserved ? "_" + name : name;
    }

    private bool ConvertToMaildirTree(string staging, string destination,
        EmailStoreMailboxConversionOptions options, EmailStoreExportBudget budget, List<EmailStoreMailboxConversionFolder> results,
        List<EmailStoreDiagnostic> diagnostics, CancellationToken cancellationToken) {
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
        diagnostics.AddRange(CollectFolderDiagnostics(report.NativeDiagnostics, Array.Empty<EmailStoreDiagnostic>(),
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

    private IReadOnlyList<EmailStoreDiagnostic> CollectFolderDiagnostics(
        IEnumerable<EmailStoreDiagnostic> reportDiagnostics, IEnumerable<EmailStoreDiagnostic> itemDiagnostics,
        string staging, string destination) {
        // Export reports repeat the session diagnostics; the conversion report lists those once.
        var session = new HashSet<EmailStoreDiagnostic>(Diagnostics);
        return reportDiagnostics.Where(diagnostic => !session.Contains(diagnostic))
            .Concat(itemDiagnostics)
            .Select(diagnostic => RebaseDiagnostic(diagnostic, staging, destination)).ToArray();
    }

    private static EmailStoreDiagnostic RebaseDiagnostic(EmailStoreDiagnostic diagnostic, string staging,
        string destination) {
        if (diagnostic.Location == null ||
            !diagnostic.Location.StartsWith(staging, StringComparison.Ordinal)) return diagnostic;
        return new EmailStoreDiagnostic(diagnostic.Code, diagnostic.Message, diagnostic.Severity,
            string.Concat(destination, diagnostic.Location.Substring(staging.Length)), diagnostic.Operation,
            diagnostic.ByteOffset, diagnostic.LimitName, diagnostic.ActualValue, diagnostic.MaximumValue,
            diagnostic.Disposition, diagnostic.DataLossRisk, diagnostic.SuggestedAction, diagnostic.IsRetryable);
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
