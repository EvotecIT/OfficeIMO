using OfficeIMO.Core.Internal;
using OfficeIMO.Email;

namespace OfficeIMO.Email.Store;

public sealed partial class EmailStorePstMutationTransaction {
    /// <summary>
    /// Writes and verifies a staged Unicode PST, asynchronously flushes the staged artifact and optional byte-for-byte
    /// backup, then atomically replaces the original. Ordered PST serialization and semantic comparison remain
    /// synchronous stateful phases and are not hidden in a worker-thread wrapper.
    /// </summary>
    public async Task<EmailStorePstMutationReport> CommitAsync(
        CancellationToken cancellationToken = default) {
        ThrowIfUnavailable();
        EnsureItemsIndexed(cancellationToken);
        if (!HasChanges()) {
            throw new InvalidOperationException("No effective PST mutations have been staged.");
        }
        EmailStorePstMutationPlan plan = DryRun(cancellationToken);

        string stagingPath = OfficeFileCommit.CreateStagingPath(_sourcePath);
        string? backupStagingPath = null;
        try {
            var folderMap = new Dictionary<string, string>(StringComparer.Ordinal);
            var folderParentMap = new Dictionary<string, string?>(StringComparer.Ordinal);
            var itemMap = new Dictionary<string, string>(StringComparer.Ordinal);
            var verificationMappings = new List<VerificationMapping>();
            EmailStorePstWriteReport writeReport;
            var writerOptions = new EmailStorePstWriterOptions {
                DisplayName = _source!.DisplayName,
                FileConflict = OfficeFileConflictPolicy.Fail,
                LossPolicy = OfficeLossPolicy.Report,
                MaxOutputBytes = _options.MaxOutputBytes,
                MaxFolders = _options.MaxFolders,
                MaxItems = _options.MaxItems,
                MaxNestedMessageDepth = _options.MaxNestedMessageDepth,
                KeepCheckpoint = false
            };
            using (EmailStorePstWriter writer = EmailStorePstWriter.Create(stagingPath, writerOptions)) {
                if (!_folders.Values.Any(folder => !folder.Deleted && folder.IsMappedSystemFolder)) {
                    writer.SuppressWriterOwnedSpamSearchFolder();
                }
                BuildFolderMap(writer, folderMap, folderParentMap, cancellationToken);
                FailOnFidelityDiagnostics();
                var readOptions = new EmailStoreItemReadOptions {
                    Parts = EmailStoreItemReadParts.All,
                    PreferStreamingAttachmentContent = true
                };
                int activeItems = _items!.Values.Count(static item => !item.Deleted);
                foreach (ItemState item in _items.Values.OrderBy(value => value.Id, StringComparer.Ordinal)) {
                    cancellationToken.ThrowIfCancellationRequested();
                    if (item.Deleted) continue;
                    if (!folderMap.TryGetValue(item.FolderId, out string? destinationFolder)) {
                        throw new InvalidDataException("An active item references an unmapped folder.");
                    }
                    EmailDocument document = item.Document ??
                        _source.ReadItem(item.Source!, readOptions, cancellationToken).Document;
                    EmailStoreItemId destinationItem = writer.AddItem(new EmailStoreFolderId(destinationFolder), document,
                        item.IsAssociated, cancellationToken);
                    itemMap.Add(item.Id, destinationItem.Value);
                    ReportProgress(OfficeProgressStage.Rendering, itemMap.Count, activeItems);
                    verificationMappings.Add(new VerificationMapping(item,
                        destinationFolder, destinationItem.Value));
                    if (item.Source?.IsOrphaned == true) {
                        _diagnostics.Add(EmailDiagnostic.ForStore(
                            "EMAIL_STORE_PST_MUTATE_ORPHAN_RECOVERED",
                            "An item absent from its source contents table was recovered from the source index and retained.",
                            OfficeDiagnosticSeverity.Information, item.Id));
                    }
                }
                writeReport = writer.Complete(cancellationToken);
                _diagnostics.AddRange(writeReport.NativeDiagnostics);
            }

            await FlushFileAsync(stagingPath, cancellationToken).ConfigureAwait(false);
            FailOnFidelityDiagnostics();
            EmailStorePstVerificationReport? verification = _options.VerifyAfterWrite
                ? VerifyStagedPst(stagingPath, folderMap, folderParentMap,
                    verificationMappings, cancellationToken)
                : null;
            if (verification?.IsSuccessful == false) {
                throw new InvalidDataException(
                    "The staged PST did not match the intended folder and item semantics; the original was not changed.");
            }
            FailOnFidelityDiagnostics();
            cancellationToken.ThrowIfCancellationRequested();

            ReportProgress(OfficeProgressStage.Saving, itemMap.Count, itemMap.Count);
            string? committedBackupPath = null;
            cancellationToken.ThrowIfCancellationRequested();
            _source.Dispose();
            _source = null;
            EnsureSourceUnchanged();
            if (_options.BackupPath != null) {
                backupStagingPath = OfficeFileCommit.CreateStagingPath(_options.BackupPath);
                OfficeFileCommit.EnsureTargetDirectory(_options.BackupPath);
                await CopyFileAsync(backupStagingPath, cancellationToken).ConfigureAwait(false);
                cancellationToken.ThrowIfCancellationRequested();
                EnsureSourceUnchanged();
                OfficeFileCommit.CommitTemporaryFileAtomically(backupStagingPath, _options.BackupPath,
                    OfficeFileCommit.ForSave(_options.BackupFileConflict, nameof(_options.BackupFileConflict)));
                backupStagingPath = null;
                committedBackupPath = _options.BackupPath;
            }
            OfficeFileCommit.CommitTemporaryFileAtomicallyForLockedMutation(
                stagingPath, _sourcePath);
            stagingPath = string.Empty;
            _committed = true;
            writeReport = new EmailStorePstWriteReport(_sourcePath, writeReport.FolderCount,
                writeReport.ItemCount, new FileInfo(_sourcePath).Length,
                writeReport.NativeDiagnostics, writeReport.DiagnosticsTruncated);
            ReportProgress(OfficeProgressStage.Completed, itemMap.Count, itemMap.Count, writeReport.BytesWritten);
            return CreateCommittedReport(committedBackupPath, plan, writeReport, verification,
                folderMap, itemMap);
        } catch {
            Dispose();
            throw;
        } finally {
            OfficeFileCommit.DeleteIfExists(stagingPath);
            OfficeFileCommit.DeleteIfExists(backupStagingPath);
        }
    }

    private static async Task FlushFileAsync(string path, CancellationToken cancellationToken) {
        using (var stream = new FileStream(path, FileMode.Open, FileAccess.Write, FileShare.Read,
                   128 * 1024, FileOptions.Asynchronous | FileOptions.SequentialScan)) {
            await stream.FlushAsync(cancellationToken).ConfigureAwait(false);
        }
    }

    private async Task CopyFileAsync(string destinationPath,
        CancellationToken cancellationToken) {
        using (FileStream source = OpenBackupSourceStream(isAsync: true))
        using (var destination = new FileStream(destinationPath, FileMode.CreateNew, FileAccess.Write,
                   FileShare.None, 128 * 1024,
                   FileOptions.Asynchronous | FileOptions.SequentialScan)) {
            await source.CopyToAsync(destination, 128 * 1024, cancellationToken).ConfigureAwait(false);
            await destination.FlushAsync(cancellationToken).ConfigureAwait(false);
            if (destination.Length != source.Length) {
                throw new IOException("The staged PST backup length does not match the source.");
            }
        }
    }
}
