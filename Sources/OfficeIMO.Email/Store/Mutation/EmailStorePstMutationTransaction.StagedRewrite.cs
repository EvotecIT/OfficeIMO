using OfficeIMO.Core.Internal;
using OfficeIMO.Email;
using System.Diagnostics.CodeAnalysis;

namespace OfficeIMO.Email.Store;

public sealed partial class EmailStorePstMutationTransaction {
    /// <summary>
    /// The steps of one commit, which copy the backup in between synchronously or asynchronously. Disposing it removes the
    /// files that were staged and not committed.
    /// </summary>
    private sealed class StagedRewrite : IDisposable {
        private readonly EmailStorePstMutationTransaction _transaction;
        private readonly CancellationToken _cancellationToken;
        private readonly EmailStorePstMutationPlan _plan;
        private readonly Dictionary<string, string> _folderMap = new(StringComparer.Ordinal);
        private readonly Dictionary<string, string> _itemMap = new(StringComparer.Ordinal);
        private EmailStorePstWriteReport? _writeReport;
        private EmailStorePstVerificationReport? _verification;
        private string? _stagingPath;
        private string? _backupStagingPath;
        private string? _committedBackupPath;

        internal StagedRewrite(EmailStorePstMutationTransaction transaction, CancellationToken cancellationToken) {
            _transaction = transaction;
            _cancellationToken = cancellationToken;
            transaction.ThrowIfUnavailable();
            transaction.EnsureItemsIndexed(cancellationToken);
            if (!transaction.HasChanges()) {
                throw new InvalidOperationException("No effective PST mutations have been staged.");
            }
            _plan = transaction.DryRun(cancellationToken);
            _stagingPath = OfficeFileCommit.CreateStagingPath(transaction._sourcePath);
        }

        private EmailStorePstMutationOptions Options => _transaction._options;

        /// <summary>Writes the new PST beside the original and verifies it when the options ask for it.</summary>
        internal void Write() {
            var folderParentMap = new Dictionary<string, string?>(StringComparer.Ordinal);
            var verificationMappings = new List<VerificationMapping>();
            EmailStore source = _transaction._source!;
            var writerOptions = new EmailStorePstWriterOptions {
                DisplayName = source.DisplayName,
                FileConflict = OfficeFileConflictPolicy.Fail,
                // The transaction owns the final fidelity gate so it can combine late source-read
                // diagnostics with writer diagnostics before deciding whether replacement is safe.
                LossPolicy = OfficeLossPolicy.Report,
                MaxOutputBytes = Options.MaxOutputBytes,
                MaxFolders = Options.MaxFolders,
                MaxItems = Options.MaxItems,
                MaxNestedMessageDepth = Options.MaxNestedMessageDepth,
                KeepCheckpoint = false
            };
            using (EmailStorePstWriter writer = EmailStorePstWriter.Create(_stagingPath!, writerOptions)) {
                if (!_transaction._folders.Values.Any(folder => !folder.Deleted && folder.IsMappedSystemFolder)) {
                    writer.SuppressWriterOwnedSpamSearchFolder();
                }
                _transaction.BuildFolderMap(writer, _folderMap, folderParentMap, _cancellationToken);
                _transaction.FailOnFidelityDiagnostics();
                var readOptions = new EmailStoreItemReadOptions {
                    Parts = EmailStoreItemReadParts.All,
                    PreferStreamingAttachmentContent = true
                };
                int activeItems = _transaction._items!.Values.Count(static item => !item.Deleted);
                foreach (ItemState item in _transaction._items.Values.OrderBy(value => value.Id, StringComparer.Ordinal)) {
                    _cancellationToken.ThrowIfCancellationRequested();
                    if (item.Deleted) continue;
                    if (!_folderMap.TryGetValue(item.FolderId, out string? destinationFolder)) {
                        throw new InvalidDataException("An active item references an unmapped folder.");
                    }
                    EmailDocument document = item.Document ??
                        source.ReadItem(item.Source!, readOptions, _cancellationToken).Document;
                    EmailStoreItemId destinationItem = writer.AddItem(new EmailStoreFolderId(destinationFolder), document,
                        item.IsAssociated, _cancellationToken);
                    _itemMap.Add(item.Id, destinationItem.Value);
                    _transaction.ReportProgress(OfficeProgressStage.Rendering, _itemMap.Count, activeItems);
                    verificationMappings.Add(new VerificationMapping(item,
                        destinationFolder, destinationItem.Value));
                    if (item.Source?.IsOrphaned == true) {
                        _transaction._diagnostics.Add(EmailDiagnostic.ForStore(
                            "EMAIL_STORE_PST_MUTATE_ORPHAN_RECOVERED",
                            "An item absent from its source contents table was recovered from the source index and retained.",
                            OfficeDiagnosticSeverity.Information, item.Id));
                    }
                }
                _writeReport = writer.Complete(_cancellationToken);
                _transaction._diagnostics.AddRange(_writeReport.WriterDiagnostics);
            }

            _transaction.FailOnFidelityDiagnostics();
            if (Options.VerifyAfterWrite) {
                _verification = _transaction.VerifyStagedPst(_stagingPath!, _folderMap, folderParentMap,
                    verificationMappings, _cancellationToken);
                if (!_verification.IsSuccessful) {
                    throw new InvalidDataException(
                        "The staged PST did not match the intended folder and item semantics; the original was not changed.");
                }
                _transaction.FailOnFidelityDiagnostics();
            }
            _cancellationToken.ThrowIfCancellationRequested();
        }

        /// <summary>Closes the original, and names the file to copy it to when a backup was asked for.</summary>
        internal bool TryStageBackup([NotNullWhen(true)] out string? path) {
            _transaction.ReportProgress(OfficeProgressStage.Saving, _itemMap.Count, _itemMap.Count);
            _cancellationToken.ThrowIfCancellationRequested();
            _transaction._source!.Dispose();
            _transaction._source = null;
            _transaction.EnsureSourceUnchanged();
            path = null;
            if (Options.BackupPath == null) return false;
            path = _backupStagingPath = OfficeFileCommit.CreateStagingPath(Options.BackupPath);
            OfficeFileCommit.EnsureTargetDirectory(Options.BackupPath);
            return true;
        }

        internal void CommitBackup() {
            _cancellationToken.ThrowIfCancellationRequested();
            _transaction.EnsureSourceUnchanged();
            OfficeFileCommit.CommitTemporaryFileAtomically(_backupStagingPath!, Options.BackupPath!,
                OfficeFileCommit.ForSave(Options.BackupFileConflict, nameof(Options.BackupFileConflict)));
            _backupStagingPath = null;
            _committedBackupPath = Options.BackupPath;
        }

        /// <summary>Replaces the original with the new PST.</summary>
        internal EmailStorePstMutationReport Commit() {
            string destination = _transaction._sourcePath;
            // The lock on the file lets it be replaced atomically while other writers that use the lock wait. A program
            // that ignores the lock can still replace the file.
            OfficeFileCommit.CommitTemporaryFileAtomicallyForLockedMutation(_stagingPath!, destination);
            _stagingPath = null;
            _transaction._committed = true;
            EmailStorePstWriteReport writeReport = _writeReport!.WithDestination(destination, new FileInfo(destination).Length);
            _transaction.ReportProgress(OfficeProgressStage.Completed, _itemMap.Count, _itemMap.Count, writeReport.BytesWritten);
            return _transaction.CreateCommittedReport(_committedBackupPath, _plan, writeReport, _verification, _folderMap, _itemMap);
        }

        public void Dispose() {
            OfficeFileCommit.DeleteIfExists(_stagingPath);
            OfficeFileCommit.DeleteIfExists(_backupStagingPath);
        }
    }
}
