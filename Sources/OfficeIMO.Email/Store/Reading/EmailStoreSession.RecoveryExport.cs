using OfficeIMO.Core.Internal;
using OfficeIMO.Email;

namespace OfficeIMO.Email.Store;

public sealed partial class EmailStoreSession {
    /// <summary>
    /// Discovers source-index orphans, exports each readable item independently, and records original item/folder
    /// evidence in a manifest. An isolated corrupt item does not invalidate successful artifacts when continuation
    /// is enabled. The source store is never modified. A source that changes during the export is reported as the error
    /// <c>EMAIL_STORE_EXPORT_SOURCE_CHANGED</c>. For a PST, OST or NSF, only another length or last write time tells of a change.
    /// </summary>
    /// <exception cref="OfficeConversionException">A message lost content while <see cref="OfficeOutputOptions.LossPolicy"/> is
    /// <see cref="OfficeLossPolicy.Fail"/>. The messages without loss are written, and the exception carries the report.</exception>
    /// <exception cref="OfficeLimitExceededException">The messages exceed <see cref="OfficeOutputOptions.MaxOutputBytes"/>. The
    /// messages before the limit are written.</exception>
    public EmailStoreRecoveryExportReport SaveRecoverableItemsAsDirectory(
        string destinationDirectory,
        EmailStoreRecoveryExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(destinationDirectory);
        ThrowIfDisposed();
        EmailStoreRecoveryExportOptions effective = EmailStoreRecoveryExportOptions.Snapshot(options);
        OfficeFileCommit.ConflictPolicy conflict = OfficeFileCommit.ForSave(effective.FileConflict, nameof(effective.FileConflict));
        string root = Path.GetFullPath(destinationDirectory);
        ThrowIfStoreSourceDestination(root, "Recovery export");
        Directory.CreateDirectory(root);

        EmailStoreRecoveryReport discovery = DiscoverRecoverableItems(
            effective.DiscoveryOptions, cancellationToken);
        var writer = new EmailDocumentWriter(effective.MessageOptions);
        var budget = new EmailStoreExportBudget(effective.MaxOutputBytes);
        var paths = new EmailStoreExportPathBuilder(root, Folders, effective.Output.PreserveFolderHierarchy);
        var entries = new List<EmailStoreExportEntry>(discovery.RecoveredItems.Count);
        bool keepsManifest = CanWriteManifest(effective.Output.WriteManifest, root, "officeimo-email-store-recovery.tsv", effective.FileConflict);
        using IDisposable? bulkRead = BeginBulkRead(cancellationToken);
        foreach (EmailStoreItemReference reference in discovery.RecoveredItems) {
            cancellationToken.ThrowIfCancellationRequested();
            EmailStoreExportEntry entry = ExportItem(
                reference, effective.Format, keepsManifest, conflict, effective.LossPolicy, writer, budget, paths, cancellationToken);
            entries.Add(entry);
            budget.ReportItem(effective, entries.Count, root);
            if (budget.Exceeded || !entry.Succeeded && !effective.Output.ContinueOnError) break;
        }

        var diagnostics = new List<EmailStoreDiagnostic>();
        EndDirectoryExport(bulkRead, root, diagnostics);
        bool sourceChanged = diagnostics.Count > 0;
        string? manifestPath = null;
        if (effective.Output.WriteManifest) {
            string candidate = Path.Combine(root, "officeimo-email-store-recovery.tsv");
            if (File.Exists(candidate) && conflict == OfficeFileCommit.ConflictPolicy.FailIfExists) {
                diagnostics.Add(new EmailStoreDiagnostic(
                    "EMAIL_STORE_RECOVERY_MANIFEST_EXISTS",
                    "The recovery manifest already exists and FileConflict is Fail.",
                    OfficeDiagnosticSeverity.Warning,
                    candidate));
            } else {
                try {
                    WriteExportManifest(candidate, root, entries, conflict == OfficeFileCommit.ConflictPolicy.Replace);
                    manifestPath = candidate;
                } catch (Exception exception) when (
                    exception is IOException || exception is UnauthorizedAccessException) {
                    diagnostics.Add(new EmailStoreDiagnostic(
                        "EMAIL_STORE_RECOVERY_MANIFEST_FAILED",
                        exception.Message,
                        OfficeDiagnosticSeverity.Error,
                        candidate));
                }
            }
        }
        budget.ThrowIfExceeded();
        budget.ReportCompleted(effective, entries.Count, root);
        var report = new EmailStoreRecoveryExportReport(root, discovery, manifestPath,
            entries.AsReadOnly(), discovery.Diagnostics.Concat(diagnostics).ToArray());
        if (effective.LossPolicy == OfficeLossPolicy.Fail && (sourceChanged ||
            entries.Any(static entry => entry.Diagnostics.Any(EmailStoreFidelityProjection.HasLoss)))) {
            throw new OfficeConversionException(EmailStoreFidelityProjection.IncompleteMessage(entries.Count(static entry => entry.Succeeded),
                entries.Count, entries.SelectMany(static entry => entry.Diagnostics).Concat(diagnostics)), report);
        }
        return report;
    }
}
