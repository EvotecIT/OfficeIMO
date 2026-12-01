using OfficeIMO.Core.Internal;
using OfficeIMO.Internal;

namespace OfficeIMO.Email.Store;

public sealed partial class EmailStoreSession {
    internal static FileStream AcquirePstPublicationLock(string destination, CancellationToken cancellationToken) =>
        AcquirePstPublicationKey(OfficePathIdentity.NormalizeDirectoryEntry(destination), cancellationToken);

    private static FileStream AcquirePstPublicationKey(string key, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        string appData = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
        string directory = Path.Combine(string.IsNullOrEmpty(appData) ? Path.GetTempPath() : appData,
            "OfficeIMO", "pst-publication-locks");
        Directory.CreateDirectory(directory);
        string lockName = EmailHashing.ComputeSha256HexLower(key) + ".lock";
        // Keep the empty entry after closing the handle. Unlinking it could let a second process
        // acquire a distinct inode while another process still holds the original lock.
        try {
            return new FileStream(Path.Combine(directory, lockName), FileMode.OpenOrCreate,
                FileAccess.ReadWrite, FileShare.None, 1, FileOptions.None);
        } catch (IOException exception) {
            throw new IOException("The PST publication lock could not be acquired. Retry after concurrent publication completes.", exception);
        }
    }

    internal static void PublishStagedPst(string stage, string destination, bool overwrite,
        CancellationToken cancellationToken) {
        using FileStream publication = AcquirePstPublicationLock(destination, cancellationToken);
        CommitStagedPst(stage, destination, overwrite, cancellationToken);
    }

    private static void CommitStagedPst(string stage, string destination, bool overwrite,
        CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        OfficeFileCommit.CommitTemporaryFileAtomically(stage, destination,
            overwrite ? OfficeFileCommit.ConflictPolicy.Replace : OfficeFileCommit.ConflictPolicy.FailIfExists);
    }

    // Publish the companion first. The destination PST is the commit boundary and stays intact
    // if the manifest cannot be installed. Compensate for a subsequent PST failure.
    private static void PublishPstWithManifest(string pstStage, string pstDestination,
        string manifestStage, string manifestDestination, bool overwrite,
        List<EmailStoreDiagnostic> diagnostics, CancellationToken cancellationToken) {
        using var publication = new PstPublicationLocks(new[] { pstDestination, manifestDestination }, cancellationToken);
        void PublishPst() => CommitStagedPst(pstStage, pstDestination, overwrite, cancellationToken);

        string installedIdentity = EmailStorePathIdentity.GetPhysicalIdentityKey(manifestStage);
        bool IsInstalledManifest(string candidate) => string.Equals(installedIdentity,
            EmailStorePathIdentity.GetPhysicalIdentityKey(candidate), StringComparison.Ordinal);

        if (overwrite && File.Exists(manifestDestination)) {
            string previousIdentity = EmailStorePathIdentity.GetPhysicalIdentityKey(manifestDestination);
            bool published = OfficeFileCommit.TryCommitTemporaryFileAtomicallyIfDestinationUnchangedAndFinalize(
                manifestStage, manifestDestination, candidate => string.Equals(previousIdentity,
                    EmailStorePathIdentity.GetPhysicalIdentityKey(candidate), StringComparison.Ordinal),
                installedFileMatchesExpected: IsInstalledManifest,
                beforeCommitFinalized: _ => PublishPst(), backupCleanupFailed: (backup, exception) =>
                    diagnostics.Add(new EmailStoreDiagnostic("EMAIL_STORE_PST_MANIFEST_BACKUP_RETAINED",
                        exception.Message, EmailStoreDiagnosticSeverity.Information, backup)));
            if (!published) throw new IOException("The verification manifest changed during PST publication.");
            return;
        }

        OfficeFileCommit.CommitTemporaryFileAtomically(manifestStage, manifestDestination,
            OfficeFileCommit.ConflictPolicy.FailIfExists);
        try {
            PublishPst();
        } catch (Exception publishException) {
            try {
                OfficeFileCommit.TryDeleteIfUnchanged(manifestDestination, IsInstalledManifest);
            } catch (Exception rollbackException) when (
                rollbackException is IOException || rollbackException is UnauthorizedAccessException) {
                throw new IOException("The PST could not be published and manifest rollback failed.",
                    new AggregateException(publishException, rollbackException));
            }
            throw;
        }
    }

    private sealed class PstPublicationLocks : IDisposable {
        private readonly List<FileStream> _held = new List<FileStream>();

        internal PstPublicationLocks(IEnumerable<string> destinations, CancellationToken cancellationToken) {
            try {
                string? previous = null;
                foreach (string key in destinations.Select(OfficePathIdentity.NormalizeDirectoryEntry)
                             .OrderBy(static key => key, StringComparer.Ordinal)) {
                    if (string.Equals(previous, key, StringComparison.Ordinal))
                        throw new IOException("PST publication requires distinct destination entries.");
                    _held.Add(AcquirePstPublicationKey(key, cancellationToken));
                    previous = key;
                }
            } catch {
                Dispose();
                throw;
            }
        }

        public void Dispose() {
            for (int index = _held.Count - 1; index >= 0; index--) _held[index].Dispose();
        }
    }
}
