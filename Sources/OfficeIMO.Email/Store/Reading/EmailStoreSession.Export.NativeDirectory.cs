using OfficeIMO.Core.Internal;
using OfficeIMO.Email;

namespace OfficeIMO.Email.Store;

public sealed partial class EmailStoreSession {
    /// <summary>Exports selected items to a Maildir or EMLX directory tree without modifying the source.</summary>
    public EmailStoreExportReport ExportToNativeDirectory(string destinationDirectory,
        EmailStoreNativeDirectoryExportOptions options, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(destinationDirectory);
        ArgumentNullException.ThrowIfNull(options);
        ThrowIfDisposed();
        string root = Path.GetFullPath(destinationDirectory);
        ThrowIfStoreSourceDestination(root, "Native directory export");
        Directory.CreateDirectory(root);
        var entries = new List<EmailStoreExportEntry>();
        var exportDiagnostics = new List<EmailStoreDiagnostic>();
        var paths = new EmailStoreExportPathBuilder(root, Folders, options.PreserveFolderHierarchy);
        var messageWriter = new EmailDocumentWriter(options.MessageOptions);
        var emlxWriter = new EmailStoreEmlxWriter(options.EmlxOptions);
        var enumeration = new EmailStoreEnumerationOptions(options.FolderId, options.IncludeDescendants,
            options.IncludeAssociatedItems, options.IncludeOrphanedItems,
            // Skipped search-folder references must not use up the one-past-the-limit probe that detects truncation.
            options.SkipSearchFolders || options.MaxItems == int.MaxValue ? int.MaxValue : options.MaxItems + 1);
        bool truncated = false;
        bool maildirFlagsCouldNotBeWritten = false;
        var maildirInfoSuffixSupport = new Dictionary<string, bool>(StringComparer.Ordinal);
        int attempted = 0;
        HashSet<string>? searchFolders = options.SkipSearchFolders
            ? new HashSet<string>(Folders.Where(static folder => folder.IsSearchFolder)
                .Select(static folder => folder.Id), StringComparer.Ordinal)
            : null;
        foreach (EmailStoreItemReference reference in EnumerateItems(enumeration, cancellationToken)) {
            cancellationToken.ThrowIfCancellationRequested();
            if (searchFolders != null && searchFolders.Contains(reference.FolderId)) continue;
            if (attempted >= options.MaxItems) { truncated = true; break; }
            attempted++;
            EmailStoreExportEntry entry = options.Format == EmailStoreNativeDirectoryFormat.Maildir
                ? ExportMaildirItem(reference, options, messageWriter, paths, maildirInfoSuffixSupport,
                    ref maildirFlagsCouldNotBeWritten, cancellationToken)
                : ExportEmlxItem(reference, options, emlxWriter, paths, cancellationToken);
            entries.Add(entry);
            if (!entry.Succeeded && !options.ContinueOnError) break;
        }

        if (maildirFlagsCouldNotBeWritten) {
            exportDiagnostics.Add(new EmailStoreDiagnostic(
                "EMAIL_STORE_MAILDIR_FLAGS_MANIFEST_ONLY",
                "The destination file system does not permit the Maildir ':2,' suffix; messages were delivered to new and flag state remains in the export manifest.",
                EmailStoreDiagnosticSeverity.Warning,
                root));
        }
        string? manifestPath = null;
        if (options.WriteManifest) {
            string candidate = Path.Combine(root, "officeimo-email-store-export.tsv");
            try {
                if (File.Exists(candidate) && !options.OverwriteExisting) {
                    exportDiagnostics.Add(new EmailStoreDiagnostic(
                        "EMAIL_STORE_EXPORT_MANIFEST_EXISTS",
                        "The export manifest already exists and overwriteExisting is false.",
                        EmailStoreDiagnosticSeverity.Warning, candidate));
                } else {
                    WriteExportManifest(candidate, root, entries, options.OverwriteExisting);
                    manifestPath = candidate;
                }
            } catch (Exception exception) when (exception is IOException || exception is UnauthorizedAccessException) {
                exportDiagnostics.Add(new EmailStoreDiagnostic("EMAIL_STORE_EXPORT_MANIFEST_FAILED",
                    exception.Message, EmailStoreDiagnosticSeverity.Error, candidate));
            }
        }
        return new EmailStoreExportReport(root, truncated, manifestPath, entries,
            Diagnostics.Concat(exportDiagnostics).ToArray());
    }

    private EmailStoreExportEntry ExportMaildirItem(EmailStoreItemReference reference,
        EmailStoreNativeDirectoryExportOptions options, EmailDocumentWriter writer,
        EmailStoreExportPathBuilder paths, IDictionary<string, bool> infoSuffixSupport,
        ref bool flagsCouldNotBeWritten,
        CancellationToken cancellationToken) {
        var diagnostics = new List<EmailStoreDiagnostic>();
        string? destinationPath = null;
        long bytesWritten = 0;
        string? temporaryPath = null;
        string? maildirFlags = null;
        DateTimeOffset? receivedAt = null;
        try {
            EmailStoreItem item = ReadItem(reference, EmailStoreItemReadOptions.Default, cancellationToken);
            AddOstContentAvailabilityDiagnostic(item, "export-maildir", diagnostics);
            receivedAt = item.Document.ReceivedDate;
            AddReceivedDateExportDiagnostic(item.Document, EmailFileFormat.Eml, options.WriteManifest,
                reference.Id, diagnostics);
            string folder = paths.GetItemDirectory(reference);
            string currentDirectory = Path.Combine(folder, "cur");
            string newDirectory = Path.Combine(folder, "new");
            string temporaryDirectory = Path.Combine(folder, "tmp");
            Directory.CreateDirectory(currentDirectory);
            Directory.CreateDirectory(newDirectory);
            Directory.CreateDirectory(temporaryDirectory);

            string flags = GetMaildirFlags(item.Document);
            maildirFlags = flags;
            bool supportsInfoSuffix = GetMaildirInfoSuffixSupport(temporaryDirectory, infoSuffixSupport) &&
                                      GetMaildirInfoSuffixSupport(currentDirectory, infoSuffixSupport);
            bool useCurrent = supportsInfoSuffix;
            string fileName = BuildMaildirFileName(reference.Id, useCurrent ? flags : null);
            string finalDirectory = useCurrent ? currentDirectory : newDirectory;
            string candidate = Path.Combine(finalDirectory, fileName);
            if (File.Exists(candidate) && !options.OverwriteExisting)
                throw new IOException("The Maildir destination item already exists.");

            temporaryPath = OfficeFileCommit.CreateTemporaryPath(
                Path.Combine(temporaryDirectory, "message"));
            EmailWriteResult result;
            using (var stream = new FileStream(temporaryPath, FileMode.CreateNew, FileAccess.Write, FileShare.None)) {
                result = writer.Write(item.Document, stream, EmailFileFormat.Eml);
                stream.Flush();
            }
            foreach (EmailDiagnostic diagnostic in result.Diagnostics)
                diagnostics.Add(ConvertDiagnostic(diagnostic, reference.Id));
            if (!result.HasErrors) {
                OfficeFileCommit.CommitTemporaryFile(temporaryPath, candidate,
                    options.OverwriteExisting ? OfficeFileCommit.ConflictPolicy.Replace :
                        OfficeFileCommit.ConflictPolicy.FailIfExists);
                temporaryPath = null;
                destinationPath = candidate;
                bytesWritten = result.BytesWritten;
                if (flags.Length > 0 && !supportsInfoSuffix) flagsCouldNotBeWritten = true;
            }
        } catch (Exception exception) when (exception is InvalidDataException || exception is NotSupportedException ||
                                             exception is IOException || exception is UnauthorizedAccessException ||
                                             exception is EmailStoreLimitExceededException ||
                                             exception is EmailLimitExceededException) {
            diagnostics.Add(new EmailStoreDiagnostic("EMAIL_STORE_MAILDIR_EXPORT_FAILED", exception.Message,
                EmailStoreDiagnosticSeverity.Error, "item/" + reference.Id));
        } finally {
            if (temporaryPath != null) OfficeFileCommit.DeleteIfExists(temporaryPath);
        }
        return new EmailStoreExportEntry(reference, destinationPath, bytesWritten, diagnostics, maildirFlags, receivedAt);
    }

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
        EmailStoreNativeDirectoryExportOptions options, EmailStoreEmlxWriter writer,
        EmailStoreExportPathBuilder paths, CancellationToken cancellationToken) {
        var diagnostics = new List<EmailStoreDiagnostic>();
        string? destinationPath = null;
        long bytesWritten = 0;
        string? temporaryPath = null;
        DateTimeOffset? receivedAt = null;
        try {
            EmailStoreItem item = ReadItem(reference, EmailStoreItemReadOptions.Default, cancellationToken);
            receivedAt = item.Document.ReceivedDate;
            AddReceivedDateExportDiagnostic(item.Document, EmailFileFormat.Emlx, options.WriteManifest,
                reference.Id, diagnostics, includeEmlxMetadata: writer.Options.IncludeMetadata);
            string extension = PropertyFlag(item.Document, "Emlx:IsPartial") ? ".partial.emlx" : ".emlx";
            string path = paths.GetItemPath(reference, item.Document.Subject, extension);
            Directory.CreateDirectory(Path.GetDirectoryName(path)!);
            if (File.Exists(path) && !options.OverwriteExisting)
                throw new IOException("The EMLX destination item already exists.");
            temporaryPath = OfficeFileCommit.CreateStagingPath(path);
            EmailWriteResult result;
            using (var stream = new FileStream(temporaryPath, FileMode.CreateNew, FileAccess.Write, FileShare.None)) {
                result = writer.Write(item.Document, stream);
                stream.Flush();
            }
            foreach (EmailDiagnostic diagnostic in result.Diagnostics)
                diagnostics.Add(ConvertDiagnostic(diagnostic, reference.Id));
            if (!result.HasErrors) {
                OfficeFileCommit.CommitTemporaryFile(temporaryPath, path,
                    options.OverwriteExisting ? OfficeFileCommit.ConflictPolicy.Replace :
                        OfficeFileCommit.ConflictPolicy.FailIfExists);
                temporaryPath = null;
                destinationPath = path;
                bytesWritten = result.BytesWritten;
            }
        } catch (Exception exception) when (exception is InvalidDataException || exception is NotSupportedException ||
                                             exception is IOException || exception is UnauthorizedAccessException ||
                                             exception is EmailStoreLimitExceededException ||
                                             exception is EmailLimitExceededException) {
            diagnostics.Add(new EmailStoreDiagnostic("EMAIL_STORE_EMLX_EXPORT_FAILED", exception.Message,
                EmailStoreDiagnosticSeverity.Error, "item/" + reference.Id));
        } finally {
            if (temporaryPath != null) OfficeFileCommit.DeleteIfExists(temporaryPath);
        }
        return new EmailStoreExportEntry(reference, destinationPath, bytesWritten, diagnostics, receivedAt: receivedAt);
    }

    private static string BuildMaildirFileName(string itemId, string? flags) {
        string infoSuffix = flags == null ? string.Empty : ":2," + flags;
        string fixedSuffix = "." + EmailStoreExportPathBuilder.GetStableHash(itemId) +
            ".officeimo" + infoSuffix;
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
        if (PropertyFlag(document, "Emlx:Flag:Flagged") ||
            document.MessageMetadata.FollowUp.Status == OutlookFollowUpStatus.Flagged) flags.Append('F');
        if (PropertyFlag(document, "Emlx:Flag:Forwarded")) flags.Append('P');
        if (PropertyFlag(document, "Emlx:Flag:Answered")) flags.Append('R');
        if (document.MessageMetadata.IsRead == true) flags.Append('S');
        if (PropertyFlag(document, "Emlx:Flag:Deleted")) flags.Append('T');
        return flags.ToString();
    }

    private static bool PropertyFlag(EmailDocument document, string name) =>
        document.Properties.TryGetValue(name, out object? value) && value is bool enabled && enabled;
}
