using OfficeIMO.Core.Internal;
using OfficeIMO.Email;

namespace OfficeIMO.Email.Store;

public sealed partial class EmailStore {
    /// <summary>Saves selected items as a Maildir or EMLX directory tree without modifying the source.</summary>
    /// <param name="destinationDirectory">The directory to write.</param>
    /// <param name="options">The native layout and export settings. Use <see cref="SaveAsMessages(string, EmailStoreExportOptions?, CancellationToken)"/>
    /// for one EML, MSG, OFT or TNEF file per item.</param>
    /// <param name="cancellationToken">Cancels the export.</param>
    /// <remarks>The source is compared with the opened one before the first and after the last message. When it changed in
    /// between, the report has the error <c>EMAIL_STORE_EXPORT_SOURCE_CHANGED</c> and <see cref="EmailStoreExportReport.HasErrors"/>
    /// is set. The files in the report are then written, but can hold changed content. Of a PST, OST or NSF only the length
    /// and the last write time are compared, after the last message.</remarks>
    /// <exception cref="InvalidDataException">An mbox, OLM or DBX file changed after the session was opened and before the
    /// export started. No message is written.</exception>
    /// <exception cref="OfficeConversionException">A message lost content while <see cref="OfficeOutputOptions.LossPolicy"/> is
    /// <see cref="OfficeLossPolicy.Fail"/>. The messages without loss are written, and the exception carries the report.</exception>
    /// <exception cref="OfficeLimitExceededException">The messages exceed <see cref="OfficeOutputOptions.MaxOutputBytes"/>. The
    /// messages before the limit are written.</exception>
    public EmailStoreExportReport SaveAsMailDirectory(string destinationDirectory,
        EmailStoreMailDirectoryExportOptions options, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(destinationDirectory);
        ArgumentNullException.ThrowIfNull(options);
        ThrowIfDisposed();
        EmailStoreMailDirectoryExportOptions effective = EmailStoreMailDirectoryExportOptions.Snapshot(options);
        var budget = new EmailStoreExportBudget(effective.MaxOutputBytes);
        EmailStoreExportReport report = SaveAsMailDirectory(destinationDirectory, effective, budget, cancellationToken);
        budget.ThrowIfExceeded();
        budget.ReportCompleted(effective, report.Entries.Count, report.DestinationPath ?? destinationDirectory);
        return AcceptDirectoryExport(report, effective.LossPolicy);
    }

    private EmailStoreExportReport SaveAsMailDirectory(string destinationDirectory, EmailStoreMailDirectoryExportOptions effective,
        EmailStoreExportBudget budget, CancellationToken cancellationToken) {
        OfficeFileCommit.ConflictPolicy conflict = OfficeFileCommit.ForSave(effective.FileConflict, nameof(effective.FileConflict));
        string root = Path.GetFullPath(destinationDirectory);
        ThrowIfStoreSourceDestination(root, "Native directory export");
        Directory.CreateDirectory(root);
        var entries = new List<EmailStoreExportEntry>();
        var exportDiagnostics = new List<EmailDiagnostic>();
        var paths = new EmailStoreExportPathBuilder(root, Folders, effective.PreserveFolderHierarchy);
        var messageWriter = new EmailDocumentWriter(effective.MessageOptions);
        var emlxWriter = new EmailStoreEmlxWriter(new EmailStoreEmlxWriterOptions {
            LossPolicy = effective.LossPolicy,
            MaxOutputBytes = long.MaxValue,
            MessageOptions = effective.MessageOptions,
            IncludeMetadata = effective.IncludeEmlxMetadata
        });
        // Skipped search-folder references must not use up the one-past-the-limit probe that detects truncation.
        EmailStoreEnumerationOptions enumeration = effective.Scope.ToEnumeration(effective.SkipSearchFolders ? int.MaxValue : ProbeLimit(effective.MaxItems));
        bool truncated = false;
        var maildirItemsWithoutFlags = new List<string>();
        bool keepsManifest = CanWriteManifest(effective.WriteManifest, root,
            MailboxDirectoryStoreSessionBackend.ExportManifestName, effective.FileConflict);
        var maildirInfoSuffixSupport = new Dictionary<string, bool>(StringComparer.Ordinal);
        int attempted = 0;
        HashSet<string>? searchFolders = effective.SkipSearchFolders
            ? new HashSet<string>(Folders.Where(static folder => folder.IsSearchFolder)
                .Select(static folder => folder.Id.Value), StringComparer.Ordinal)
            : null;
        using IDisposable? bulkRead = BeginBulkRead(cancellationToken);
        foreach (EmailStoreItemReference reference in EnumerateItems(enumeration, cancellationToken)) {
            cancellationToken.ThrowIfCancellationRequested();
            if (searchFolders != null && searchFolders.Contains(reference.FolderId.Value)) continue;
            if (attempted >= effective.MaxItems) { truncated = true; break; }
            attempted++;
            EmailStoreExportEntry entry = effective.Format == EmailStoreMailDirectoryFormat.Maildir
                ? ExportMaildirItem(reference, keepsManifest, conflict, effective.LossPolicy, budget, messageWriter, paths, maildirInfoSuffixSupport,
                    maildirItemsWithoutFlags, cancellationToken)
                : ExportEmlxItem(reference, keepsManifest, conflict, effective.LossPolicy, budget, emlxWriter, effective.IncludeEmlxMetadata, paths, cancellationToken);
            entries.Add(entry);
            budget.ReportItem(effective, entries.Count, root);
            if (budget.Exceeded) { truncated = true; break; }
            if (!entry.Succeeded && !effective.ContinueOnError) break;
        }
        EndDirectoryExport(bulkRead, root, exportDiagnostics);

        string? manifestPath = null;
        if (effective.WriteManifest) {
            string candidate = Path.Combine(root, MailboxDirectoryStoreSessionBackend.ExportManifestName);
            try {
                if (File.Exists(candidate) && conflict == OfficeFileCommit.ConflictPolicy.FailIfExists) {
                    exportDiagnostics.Add(EmailDiagnostic.ForStore(
                        "EMAIL_STORE_EXPORT_MANIFEST_EXISTS",
                        "The export manifest already exists and FileConflict is Fail.",
                        OfficeDiagnosticSeverity.Warning, candidate));
                } else {
                    WriteExportManifest(candidate, root, entries, conflict == OfficeFileCommit.ConflictPolicy.Replace);
                    manifestPath = candidate;
                    WriteFolderManifest(root, paths, !effective.SkipSearchFolders, effective.FileConflict, exportDiagnostics);
                }
            } catch (Exception exception) when (exception is IOException || exception is UnauthorizedAccessException) {
                exportDiagnostics.Add(EmailDiagnostic.ForStore("EMAIL_STORE_EXPORT_MANIFEST_FAILED",
                    exception.Message, OfficeDiagnosticSeverity.Error, candidate));
            }
        }
        if (maildirItemsWithoutFlags.Count > 0) {
            // The reader restores the state from the manifest, so it is only lost when no manifest was written.
            exportDiagnostics.Add(manifestPath != null
                ? EmailDiagnostic.ForStore("EMAIL_STORE_MAILDIR_FLAGS_MANIFEST_ONLY",
                    "The destination file system does not permit the Maildir ':2,' suffix, so read, flagged, answered and other message state is in the export manifest. OfficeIMO restores it from there; other Maildir programs show these messages as new.",
                    OfficeDiagnosticSeverity.Information, root)
                : MaildirFlagsNotWritten(root, "Messages affected: " + string.Join(", ", maildirItemsWithoutFlags.Take(20)) +
                    (maildirItemsWithoutFlags.Count > 20 ? " and " + (maildirItemsWithoutFlags.Count - 20).ToString(CultureInfo.InvariantCulture) + " more." : ".")));
        }
        AddRenamedFolderDiagnostics(paths, exportDiagnostics, createsEmptyFolders: effective.SkipSearchFolders);
        return new EmailStoreExportReport(root, truncated, manifestPath, entries,
            Diagnostics.Concat(exportDiagnostics).ToArray());
    }

    private EmailStoreExportEntry ExportMaildirItem(EmailStoreItemReference reference,
        bool writesManifest, OfficeFileCommit.ConflictPolicy conflict, OfficeLossPolicy lossPolicy, EmailStoreExportBudget budget, EmailDocumentWriter writer,
        EmailStoreExportPathBuilder paths, IDictionary<string, bool> infoSuffixSupport,
        List<string> itemsWithoutFlags,
        CancellationToken cancellationToken) {
        var diagnostics = new List<EmailDiagnostic>();
        string? destinationPath = null;
        long bytesWritten = 0;
        string? temporaryPath = null;
        string? maildirFlags = null;
        DateTimeOffset? receivedAt = null;
        try {
            EmailStoreItem item = ReadItem(reference, EmailStoreItemReadOptions.WithOriginal, cancellationToken);
            AddContentAvailabilityDiagnostic(item, "export-maildir", diagnostics);
            receivedAt = item.Document.ReceivedDate;
            string folder = paths.GetItemDirectory(reference);
            string currentDirectory = Path.Combine(folder, "cur");
            string newDirectory = Path.Combine(folder, "new");
            string temporaryDirectory = Path.Combine(folder, "tmp");
            Directory.CreateDirectory(currentDirectory);
            Directory.CreateDirectory(newDirectory);
            Directory.CreateDirectory(temporaryDirectory);

            string flags = GetMaildirFlags(item.Document);
            maildirFlags = flags;
            // When neither the file name nor a manifest can hold them, the export says so for all flags together.
            PstMailboxMetadata.HoldState(item.Document, reference.Id.Value, "export-maildir", diagnostics,
                "Flagged", "Forwarded", "Answered", "Deleted", PstMailboxMetadata.ReceivedDate);
            bool supportsInfoSuffix = GetMaildirInfoSuffixSupport(temporaryDirectory, infoSuffixSupport) &&
                                      GetMaildirInfoSuffixSupport(currentDirectory, infoSuffixSupport);
            if (flags.Length > 0 && !supportsInfoSuffix && !writesManifest) diagnostics.Add(MaildirFlagsNotWritten("item/" + reference.Id.Value));
            bool useCurrent = supportsInfoSuffix;
            string fileName = BuildMaildirFileName(reference.Id.Value, useCurrent ? flags : null);
            string finalDirectory = useCurrent ? currentDirectory : newDirectory;
            string candidate = Path.Combine(finalDirectory, fileName);
            if (File.Exists(candidate) && conflict == OfficeFileCommit.ConflictPolicy.FailIfExists)
                throw new IOException("The Maildir destination item already exists.");

            temporaryPath = OfficeFileCommit.CreateTemporaryPath(
                Path.Combine(temporaryDirectory, "message"));
            KeepOriginal(reference, item, writer.Options, cancellationToken,
                supportsInfoSuffix || writesManifest ? new[] { "Status", "X-Unsent" } : Array.Empty<string>());
            EmailSaveReport result;
            using (var stream = new FileStream(temporaryPath, FileMode.CreateNew, FileAccess.Write, FileShare.None)) {
                result = writer.Write(item.Document, stream, EmailFileFormat.Eml);
                stream.Flush();
            }
            // Maildir programs take the received time from the file time. A message without one gets its own date,
            // because the time of the export would look like a received time. Without any date it gets the start of a time
            // scale, which reads as no time.
            bool keepsTime = TrySetFileTime(temporaryPath, receivedAt ?? item.Document.Date);
            bool showsNoTime = !keepsTime && TryClearFileTime(temporaryPath);
            if (receivedAt.HasValue) {
                if (!keepsTime) AddReceivedDateExportDiagnostic(item.Document, EmailFileFormat.Eml, writesManifest,
                    reference.Id.Value, diagnostics);
            } else if (!writesManifest && !showsNoTime) {
                diagnostics.Add(MaildirReceivedTimeUnknown("item/" + reference.Id.Value, usesMessageDate: keepsTime));
            }
            foreach (EmailDiagnostic diagnostic in result.NativeDiagnostics)
                diagnostics.Add(ConvertDiagnostic(diagnostic, reference.Id.Value));
            if (!result.HasErrors && !RefusesLoss(lossPolicy, reference.Id.Value, diagnostics)) {
                budget.EnsureFits(result.BytesWritten);
                OfficeFileCommit.CommitTemporaryFile(temporaryPath, candidate, conflict);
                temporaryPath = null;
                destinationPath = candidate;
                bytesWritten = result.BytesWritten;
                budget.Add(bytesWritten);
                if (writesManifest && flags.Length > 0 && !supportsInfoSuffix) itemsWithoutFlags.Add(reference.Id.Value);
            }
        } catch (Exception exception) when (exception is InvalidDataException || exception is NotSupportedException ||
                                             exception is IOException || exception is UnauthorizedAccessException ||
                                             exception is OfficeLimitExceededException { Owner: OfficeLimitOwners.EmailStore } ||
                                             exception is OfficeLimitExceededException { Owner: OfficeLimitOwners.Email }) {
            diagnostics.Add(EmailDiagnostic.ForStore("EMAIL_STORE_MAILDIR_EXPORT_FAILED", exception.Message,
                OfficeDiagnosticSeverity.Error, "item/" + reference.Id.Value));
        } finally {
            if (temporaryPath != null) OfficeFileCommit.DeleteIfExists(temporaryPath);
        }
        return new EmailStoreExportEntry(reference, destinationPath, bytesWritten, diagnostics, maildirFlags, receivedAt);
    }

    /// <summary>Sets the time of a finished message file, and tells whether the file system kept it.</summary>
    private static bool TrySetFileTime(string path, DateTimeOffset? time) {
        if (!time.HasValue) return false;
        try {
            File.SetLastWriteTimeUtc(path, time.Value.UtcDateTime);
            // FAT keeps two-second steps. A time that also means "unknown" is not read back.
            return !MailboxDirectoryStoreSessionBackend.IsPlaceholderFileTime(time.Value.UtcDateTime) &&
                (File.GetLastWriteTimeUtc(path) - time.Value.UtcDateTime).Duration() <= TimeSpan.FromSeconds(2);
        } catch (Exception exception) when (exception is IOException || exception is UnauthorizedAccessException ||
                                             exception is ArgumentOutOfRangeException) {
            return false;
        }
    }

    /// <summary>Gives a message file a time that reads as none, and tells whether the file system kept it.</summary>
    private static bool TryClearFileTime(string path) {
        // FAT starts in 1980, in local time.
        foreach (DateTime time in new[] {
            new DateTime(1970, 1, 1, 0, 0, 0, DateTimeKind.Utc), new DateTime(1980, 1, 1, 0, 0, 0, DateTimeKind.Local).ToUniversalTime()
        }) {
            try {
                File.SetLastWriteTimeUtc(path, time);
                if (MailboxDirectoryStoreSessionBackend.IsPlaceholderFileTime(File.GetLastWriteTimeUtc(path))) return true;
            } catch (Exception exception) when (exception is IOException || exception is UnauthorizedAccessException ||
                                                 exception is ArgumentOutOfRangeException) { }
        }
        return false;
    }

    private static EmailDiagnostic MaildirReceivedTimeUnknown(string location, bool usesMessageDate) => usesMessageDate
        ? EmailDiagnostic.ForStore("EMAIL_STORE_MAILDIR_RECEIVED_TIME_FROM_DATE",
            "The message has no received time, so its file has the date of the message, and mail programs show that as the received time.",
            OfficeDiagnosticSeverity.Information, location)
        : EmailDiagnostic.ForStore("EMAIL_STORE_MAILDIR_FILE_TIME_NOT_WRITTEN",
            "The message has no received time and the file system did not accept a file time, so the time of the export reads as the received time.",
            OfficeDiagnosticSeverity.Warning, location, OfficeConversionLossKind.Approximation, operation: "export-maildir",
            suggestedAction: "Write the manifest, or export to a file system that keeps file times.");

    private static EmailDiagnostic MaildirFlagsNotWritten(string location, string? messages = null) =>
        EmailDiagnostic.ForStore("EMAIL_STORE_MAILDIR_FLAGS_NOT_WRITTEN",
            "The destination file system does not permit the Maildir ':2,' suffix and no export manifest was written, so read, flagged, answered and other message state is not in the output." +
            (messages == null ? string.Empty : " " + messages), OfficeDiagnosticSeverity.Warning, location, OfficeConversionLossKind.Omission,
            operation: "export-maildir", suggestedAction: "Write the manifest, or export to a file system that permits ':' in file names.");

    private static bool GetMaildirInfoSuffixSupport(string directory,
        IDictionary<string, bool> supportByDirectory) {
        if (supportByDirectory.TryGetValue(directory, out bool supported)) return supported;
        supported = SupportsMaildirInfoSuffix(directory);
        supportByDirectory.Add(directory, supported);
        return supported;
    }

    private static bool SupportsMaildirInfoSuffix(string directory) {
        if (Array.IndexOf(Path.GetInvalidFileNameChars(), ':') >= 0) return false;
        return ProbeMaildirInfoSuffixSupport(directory, path => {
            using (new FileStream(path, FileMode.CreateNew, FileAccess.Write, FileShare.None)) { }
        });
    }

    internal static bool ProbeMaildirInfoSuffixSupport(string directory, Action<string> createProbe) {
        ArgumentNullException.ThrowIfNull(directory);
        ArgumentNullException.ThrowIfNull(createProbe);
        string probePath = Path.Combine(directory,
            ".officeimo-maildir-suffix-probe-" + Guid.NewGuid().ToString("N") + ":2,");
        try {
            createProbe(probePath);
        } catch (Exception exception) when (exception is IOException || exception is UnauthorizedAccessException ||
                                             exception is NotSupportedException || exception is ArgumentException) {
            if (File.Exists(probePath)) File.Delete(probePath);
            return false;
        }
        File.Delete(probePath);
        return true;
    }

    private EmailStoreExportEntry ExportEmlxItem(EmailStoreItemReference reference,
        bool writesManifest, OfficeFileCommit.ConflictPolicy conflict, OfficeLossPolicy lossPolicy, EmailStoreExportBudget budget, EmailStoreEmlxWriter writer,
        bool includeMetadata, EmailStoreExportPathBuilder paths, CancellationToken cancellationToken) {
        var diagnostics = new List<EmailDiagnostic>();
        string? destinationPath = null;
        long bytesWritten = 0;
        string? temporaryPath = null;
        DateTimeOffset? receivedAt = null;
        try {
            EmailStoreItem item = ReadItem(reference, EmailStoreItemReadOptions.WithOriginal, cancellationToken);
            AddContentAvailabilityDiagnostic(item, "export-emlx", diagnostics);
            receivedAt = item.Document.ReceivedDate;
            AddReceivedDateExportDiagnostic(item.Document, EmailFileFormat.Emlx, writesManifest,
                reference.Id.Value, diagnostics, includeEmlxMetadata: includeMetadata);
            if (!includeMetadata) PstMailboxMetadata.HoldState(item.Document, reference.Id.Value, "export-emlx", diagnostics);
            else item.Document.MailboxStateHeldByTarget = new[] { "Flagged", "Forwarded", "Answered", "Deleted", PstMailboxMetadata.ReceivedDate };
            string extension = MboxStatusFlags.IsSet(item.Document, "Emlx:IsPartial") ? ".partial.emlx" : ".emlx";
            string path = paths.GetItemPath(reference, item.Document.Subject, extension);
            Directory.CreateDirectory(Path.GetDirectoryName(path)!);
            if (File.Exists(path) && conflict == OfficeFileCommit.ConflictPolicy.FailIfExists)
                throw new IOException("The EMLX destination item already exists.");
            temporaryPath = OfficeFileCommit.CreateStagingPath(path);
            // A reader adds the draft flag of the property list to the header, so the header has to say when it is not a draft.
            KeepOriginal(reference, item, writer.Options.MessageOptions, cancellationToken,
                !includeMetadata ? Array.Empty<string>() : item.Document.MessageMetadata.IsDraft ? new[] { "Status", "X-Unsent" } : new[] { "Status" });
            EmailSaveReport result;
            using (var stream = new FileStream(temporaryPath, FileMode.CreateNew, FileAccess.Write, FileShare.None)) {
                result = writer.Write(item.Document, stream);
                stream.Flush();
            }
            foreach (EmailDiagnostic diagnostic in result.NativeDiagnostics)
                diagnostics.Add(ConvertDiagnostic(diagnostic, reference.Id.Value));
            if (!result.HasErrors && !RefusesLoss(lossPolicy, reference.Id.Value, diagnostics)) {
                budget.EnsureFits(result.BytesWritten);
                OfficeFileCommit.CommitTemporaryFile(temporaryPath, path, conflict);
                temporaryPath = null;
                destinationPath = path;
                bytesWritten = result.BytesWritten;
                budget.Add(bytesWritten);
            }
        } catch (Exception exception) when (exception is InvalidDataException || exception is NotSupportedException ||
                                             exception is IOException || exception is UnauthorizedAccessException ||
                                             exception is OfficeLimitExceededException { Owner: OfficeLimitOwners.EmailStore } ||
                                             exception is OfficeLimitExceededException { Owner: OfficeLimitOwners.Email }) {
            diagnostics.Add(EmailDiagnostic.ForStore("EMAIL_STORE_EMLX_EXPORT_FAILED", exception.Message,
                OfficeDiagnosticSeverity.Error, "item/" + reference.Id.Value));
        } finally {
            if (temporaryPath != null) OfficeFileCommit.DeleteIfExists(temporaryPath);
        }
        return new EmailStoreExportEntry(reference, destinationPath, bytesWritten, diagnostics, receivedAt: receivedAt);
    }

    private static string BuildMaildirFileName(string itemId, string? flags) {
        string infoSuffix = flags == null ? string.Empty : ":2," + flags;
        string fixedSuffix = "." + EmailStoreExportPathBuilder.GetStableHash(itemId) +
            MailboxDirectoryStoreSessionBackend.ExportedMaildirExtension + infoSuffix;
        int stableBytes = EmailStoreExportPathBuilder.MaximumPortableComponentBytes -
            EmailStoreExportPathBuilder.AtomicTemporarySuffixBytes -
            Encoding.UTF8.GetByteCount(fixedSuffix);
        string stable = EmailStoreExportPathBuilder.SanitizeSegmentByUtf8Bytes(
            itemId, 96, stableBytes, "item");
        return stable + fixedSuffix;
    }

    private static string GetMaildirFlags(EmailDocument document) {
        var flags = new StringBuilder();
        if (document.MessageMetadata.IsDraft) flags.Append('D');
        if (MboxStatusFlags.IsFlagged(document)) flags.Append('F');
        if (MboxStatusFlags.IsForwarded(document)) flags.Append('P');
        if (MboxStatusFlags.IsAnswered(document)) flags.Append('R');
        if (document.MessageMetadata.IsRead == true) flags.Append('S');
        if (MboxStatusFlags.IsSet(document, "Emlx:Flag:Deleted")) flags.Append('T');
        return flags.ToString();
    }
}
