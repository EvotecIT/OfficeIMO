using OfficeIMO.Core.Internal;
using OfficeIMO.Email;

namespace OfficeIMO.Email.Store;

public sealed partial class EmailStoreSession {
    /// <summary>
    /// Discovers source-index orphans, exports each readable item independently, and records original item/folder
    /// evidence in a manifest. An isolated corrupt item does not invalidate successful artifacts when continuation
    /// is enabled. The source store is never modified.
    /// </summary>
    public EmailStoreRecoveryExportReport ExportRecoverableItemsToDirectory(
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
        foreach (EmailStoreItemReference reference in discovery.RecoveredItems) {
            cancellationToken.ThrowIfCancellationRequested();
            EmailStoreExportEntry entry = ExportItem(
                reference, effective.Format, keepsManifest, conflict, effective.LossPolicy, writer, budget, paths, cancellationToken);
            entries.Add(entry);
            budget.ReportItem(effective, entries.Count, root);
            // The failed entry names the size limit; the report keeps the discovered items that were not attempted.
            if (budget.Exceeded || !entry.Succeeded && !effective.Output.ContinueOnError) break;
        }

        var diagnostics = new List<EmailStoreDiagnostic>();
        string? manifestPath = null;
        if (effective.Output.WriteManifest) {
            string candidate = Path.Combine(root, "officeimo-email-store-recovery.tsv");
            if (File.Exists(candidate) && conflict == OfficeFileCommit.ConflictPolicy.FailIfExists) {
                diagnostics.Add(new EmailStoreDiagnostic(
                    "EMAIL_STORE_RECOVERY_MANIFEST_EXISTS",
                    "The recovery manifest already exists and FileConflict is Fail.",
                    EmailStoreDiagnosticSeverity.Warning,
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
                        EmailStoreDiagnosticSeverity.Error,
                        candidate));
                }
            }
        }
        budget.ReportCompleted(effective, entries.Count, root);
        return new EmailStoreRecoveryExportReport(root, discovery, manifestPath,
            entries.AsReadOnly(), discovery.Diagnostics.Concat(diagnostics).ToArray());
    }
}
