using OfficeIMO.Core.Internal;
using OfficeIMO.Email;
using System.Collections.ObjectModel;

namespace OfficeIMO.Email.Store;

public sealed partial class EmailStorePstMutationTransaction {
    /// <summary>
    /// Writes and verifies a staged Unicode PST, optionally commits a byte-for-byte backup, and atomically
    /// replaces the original. Any failure before the final commit leaves the original unchanged.
    /// </summary>
    public EmailStorePstMutationReport Commit(CancellationToken cancellationToken = default) {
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
                // The transaction owns the final fidelity gate so it can combine late source-read
                // diagnostics with writer diagnostics before deciding whether replacement is safe.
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
                foreach (ItemState item in _items!.Values.OrderBy(value => value.Id, StringComparer.Ordinal)) {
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
                    ReportProgress(OfficeProgressStage.Rendering, itemMap.Count);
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

            FailOnFidelityDiagnostics();
            EmailStorePstMutationVerificationReport? verification = _options.VerifyAfterWrite
                ? VerifyStagedPst(stagingPath, folderMap, folderParentMap,
                    verificationMappings, cancellationToken)
                : null;
            if (verification?.IsSuccessful == false) {
                throw new InvalidDataException(
                    "The staged PST did not match the intended folder and item semantics; the original was not changed.");
            }
            FailOnFidelityDiagnostics();
            cancellationToken.ThrowIfCancellationRequested();

            ReportProgress(OfficeProgressStage.Saving, itemMap.Count);
            string? committedBackupPath = null;
            _source.Dispose();
            _source = null;
            EnsureSourceUnchanged();
            if (_options.BackupPath != null) {
                backupStagingPath = OfficeFileCommit.CreateStagingPath(_options.BackupPath);
                OfficeFileCommit.EnsureTargetDirectory(_options.BackupPath);
                CopySourceTo(backupStagingPath);
                cancellationToken.ThrowIfCancellationRequested();
                EnsureSourceUnchanged();
                OfficeFileCommit.CommitTemporaryFileAtomically(backupStagingPath, _options.BackupPath,
                    OfficeFileCommit.ConflictPolicy.ForSave(_options.BackupFileConflict, nameof(_options.BackupFileConflict)));
                backupStagingPath = null;
                committedBackupPath = _options.BackupPath;
            }
            // The physical-file lock handle allows atomic replacement while retaining participating-writer
            // coordination; uncooperative replacers remain an explicitly documented filesystem boundary.
            OfficeFileCommit.CommitTemporaryFileAtomicallyForLockedMutation(
                stagingPath, _sourcePath);
            stagingPath = string.Empty;
            _committed = true;
            writeReport = new EmailStorePstWriteReport(_sourcePath, writeReport.FolderCount,
                writeReport.ItemCount, new FileInfo(_sourcePath).Length,
                writeReport.NativeDiagnostics, writeReport.DiagnosticsTruncated);

            ReportProgress(OfficeProgressStage.Completed, itemMap.Count, writeReport.BytesWritten);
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

    private void ReportProgress(OfficeProgressStage stage, int items, long? bytes = null) =>
        _options.Progress?.Report(new OfficeProgress(stage, items, _items!.Values.Count(static item => !item.Deleted),
            destinationPath: _sourcePath, completedBytes: bytes));

    private EmailStorePstMutationReport CreateCommittedReport(string? committedBackupPath,
        EmailStorePstMutationPlan plan, EmailStorePstWriteReport writeReport,
        EmailStorePstMutationVerificationReport? verification,
        Dictionary<string, string> folderMap, Dictionary<string, string> itemMap) {
        int createdFolders = _folders.Values.Count(folder => folder.IsCreated && !folder.Deleted);
        int renamedFolders = _folders.Values.Count(folder => !folder.IsCreated && !folder.Deleted &&
            !string.Equals(folder.Name, folder.OriginalName, StringComparison.Ordinal));
        int movedFolders = _folders.Values.Count(folder => !folder.IsCreated && !folder.Deleted &&
            !string.Equals(folder.ParentId, folder.OriginalParentId, StringComparison.Ordinal));
        int deletedFolders = _folders.Values.Count(folder => !folder.IsCreated && folder.Deleted);
        int addedItems = _items!.Values.Count(item => item.IsCreated && !item.Deleted);
        int copiedItems = _items.Values.Count(item => item.IsCreated && !item.Deleted && item.CopiedFromId != null);
        int replacedItems = _items.Values.Count(item => !item.IsCreated && !item.Deleted && item.Replaced);
        int patchedItems = _items.Values.Count(item => !item.Deleted &&
            (item.PropertyPatchChanges > 0 || item.AttachmentPatchChanges > 0));
        int movedItems = _items.Values.Count(item => !item.IsCreated && !item.Deleted &&
            (!string.Equals(item.FolderId, item.OriginalFolderId, StringComparison.Ordinal) ||
             item.IsAssociated != item.OriginalIsAssociated));
        int deletedItems = _items.Values.Count(item => !item.IsCreated && item.Deleted);
        IReadOnlyList<EmailStorePstMutationOperationResult> operationResults =
            BuildOperationResults(plan, folderMap, itemMap);
        var report = new EmailStorePstMutationReport(_sourcePath, committedBackupPath, plan,
            writeReport, verification, createdFolders, renamedFolders, movedFolders,
            deletedFolders, addedItems, copiedItems, replacedItems, patchedItems, movedItems, deletedItems,
            ToFolderIdMap(folderMap),
            ToItemIdMap(itemMap),
            operationResults,
            _diagnostics.AsReadOnly());
        _transactionLock?.Dispose();
        _transactionLock = null;
        return report;
    }

    private static IReadOnlyList<EmailStorePstMutationOperationResult> BuildOperationResults(
        EmailStorePstMutationPlan plan, IReadOnlyDictionary<string, string> folderMap,
        IReadOnlyDictionary<string, string> itemMap) {
        var results = new List<EmailStorePstMutationOperationResult>(plan.Operations.Count);
        foreach (EmailStorePstMutationPlanOperation operation in plan.Operations) {
            string? destination;
            switch (operation.Kind) {
                case EmailStorePstMutationOperationKind.CreateFolder:
                case EmailStorePstMutationOperationKind.RenameFolder:
                case EmailStorePstMutationOperationKind.MoveFolder:
                    folderMap.TryGetValue(operation.EntityId, out destination);
                    break;
                case EmailStorePstMutationOperationKind.DeleteFolder:
                case EmailStorePstMutationOperationKind.DeleteItem:
                    destination = null;
                    break;
                default:
                    itemMap.TryGetValue(operation.EntityId, out destination);
                    break;
            }
            results.Add(new EmailStorePstMutationOperationResult(operation, destination));
        }
        return results.AsReadOnly();
    }

    internal void BuildFolderMap(EmailStorePstWriter writer,
        IDictionary<string, string> folderMap,
        IDictionary<string, string?> folderParentMap,
        CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        FolderState[] activeFolders = _folders.Values.Where(folder => !folder.Deleted).ToArray();
        ValidateMappedSystemFolderParents(activeFolders);
        foreach (FolderState folder in activeFolders) {
            cancellationToken.ThrowIfCancellationRequested();
            if (folder.IsMappedSystemFolder) {
                folderMap[folder.Id] = writer.SpamSearchFolderId;
                folderParentMap[folder.Id] = writer.MessageStoreRootFolderId.Value;
                writer.ConfigureFolderMetadata(writer.SpamSearchFolderId,
                    folder.Name, folder.ContainerClass);
                continue;
            }
            if (folder.ClassificationSource != EmailStoreFolderClassificationSource.SourceIdentifier) {
                continue;
            }
            switch (folder.SpecialFolderKind) {
                case EmailStoreSpecialFolderKind.Root:
                    folderMap[folder.Id] = writer.MessageStoreRootFolderId.Value;
                    folderParentMap[folder.Id] = null;
                    writer.ConfigureFolderMetadata(writer.MessageStoreRootFolderId.Value,
                        folder.Name, folder.ContainerClass);
                    break;
                case EmailStoreSpecialFolderKind.IpmSubtree:
                    folderMap[folder.Id] = writer.RootFolderId.Value;
                    folderParentMap[folder.Id] = writer.MessageStoreRootFolderId.Value;
                    writer.ConfigureFolderMetadata(writer.RootFolderId.Value,
                        folder.Name, folder.ContainerClass);
                    break;
                case EmailStoreSpecialFolderKind.DeletedItems:
                    folderMap[folder.Id] = writer.DeletedItemsFolderId;
                    folderParentMap[folder.Id] = writer.RootFolderId.Value;
                    writer.ConfigureFolderMetadata(writer.DeletedItemsFolderId,
                        folder.Name, folder.ContainerClass);
                    break;
                case EmailStoreSpecialFolderKind.SearchRoot:
                    folderMap[folder.Id] = writer.SearchRootFolderId.Value;
                    folderParentMap[folder.Id] = writer.MessageStoreRootFolderId.Value;
                    writer.ConfigureFolderMetadata(writer.SearchRootFolderId.Value,
                        folder.Name, folder.ContainerClass);
                    break;
            }
        }

        var activeById = activeFolders.ToDictionary(folder => folder.Id, StringComparer.Ordinal);
        Dictionary<string, FolderState[]> childrenByParent = activeFolders
            .Where(folder => folder.ParentId != null)
            .GroupBy(folder => folder.ParentId!, StringComparer.Ordinal)
            .ToDictionary(group => group.Key, group => group.ToArray(), StringComparer.Ordinal);
        var ready = new Queue<FolderState>(activeFolders.Where(folder =>
            !folderMap.ContainsKey(folder.Id) && folder.ParentId != null &&
            folderMap.ContainsKey(folder.ParentId)));
        MapReadyFolderHierarchy(writer, folderMap, folderParentMap,
            childrenByParent, ready, cancellationToken);

        foreach (FolderState folder in activeFolders) {
            cancellationToken.ThrowIfCancellationRequested();
            if (folderMap.ContainsKey(folder.Id)) continue;
            bool unavailableParent = folder.ParentId == null ||
                string.Equals(folder.ParentId, folder.Id, StringComparison.Ordinal) ||
                !activeById.ContainsKey(folder.ParentId);
            if (!unavailableParent) continue;
            MapRecoveredFolder(writer, folder, folderMap, folderParentMap);
            EnqueueChildren(folder.Id, childrenByParent, ready);
            MapReadyFolderHierarchy(writer, folderMap, folderParentMap,
                childrenByParent, ready, cancellationToken);
        }

        // Any remaining component contains a parent cycle. Recover one cycle node, then
        // traverse its reverse adjacency once so descendants retain their relative hierarchy.
        foreach (FolderState start in activeFolders) {
            cancellationToken.ThrowIfCancellationRequested();
            if (folderMap.ContainsKey(start.Id)) continue;
            var path = new HashSet<string>(StringComparer.Ordinal);
            FolderState current = start;
            while (!folderMap.ContainsKey(current.Id) && path.Add(current.Id)) {
                cancellationToken.ThrowIfCancellationRequested();
                if (current.ParentId == null ||
                    !activeById.TryGetValue(current.ParentId, out FolderState? parent)) {
                    break;
                }
                current = parent;
            }
            if (folderMap.ContainsKey(current.Id)) {
                ready.Enqueue(start);
            } else {
                MapRecoveredFolder(writer, current, folderMap, folderParentMap);
                EnqueueChildren(current.Id, childrenByParent, ready);
            }
            MapReadyFolderHierarchy(writer, folderMap, folderParentMap,
                childrenByParent, ready, cancellationToken);
        }

        if (activeFolders.Any(folder => !folderMap.ContainsKey(folder.Id))) {
            throw new InvalidDataException("The source PST folder hierarchy could not be reconstructed.");
        }
    }

    private void ValidateMappedSystemFolderParents(IReadOnlyList<FolderState> activeFolders) {
        FolderState? messageStoreRoot = FindSourceIdentifiedFolder(
            activeFolders, EmailStoreSpecialFolderKind.Root);
        FolderState? ipmSubtree = FindSourceIdentifiedFolder(
            activeFolders, EmailStoreSpecialFolderKind.IpmSubtree);
        foreach (FolderState folder in activeFolders) {
            string? expectedParent;
            bool expectedParentAvailable;
            if (folder.IsMappedSystemFolder) {
                expectedParent = messageStoreRoot?.Id;
                expectedParentAvailable = messageStoreRoot != null;
            } else if (folder.ClassificationSource !=
                       EmailStoreFolderClassificationSource.SourceIdentifier) {
                continue;
            } else {
                switch (folder.SpecialFolderKind) {
                    case EmailStoreSpecialFolderKind.Root:
                        expectedParent = null;
                        expectedParentAvailable = true;
                        break;
                    case EmailStoreSpecialFolderKind.IpmSubtree:
                    case EmailStoreSpecialFolderKind.SearchRoot:
                        expectedParent = messageStoreRoot?.Id;
                        expectedParentAvailable = messageStoreRoot != null;
                        break;
                    case EmailStoreSpecialFolderKind.DeletedItems:
                        expectedParent = ipmSubtree?.Id;
                        expectedParentAvailable = ipmSubtree != null;
                        break;
                    default:
                        continue;
                }
            }
            if (expectedParentAvailable &&
                string.Equals(folder.ParentId, expectedParent, StringComparison.Ordinal)) continue;
            _diagnostics.Add(EmailDiagnostic.ForStore(
                "EMAIL_STORE_PST_MUTATE_FOLDER_PARENT_RECOVERED",
                "A source-identified system folder had an invalid parent and was attached to its canonical destination parent.",
                OfficeDiagnosticSeverity.Warning, folder.Id));
        }
    }

    private static FolderState? FindSourceIdentifiedFolder(
        IEnumerable<FolderState> folders, EmailStoreSpecialFolderKind kind) =>
        folders.FirstOrDefault(folder =>
            folder.ClassificationSource == EmailStoreFolderClassificationSource.SourceIdentifier &&
            folder.SpecialFolderKind == kind);

    private void MapReadyFolderHierarchy(EmailStorePstWriter writer,
        IDictionary<string, string> folderMap,
        IDictionary<string, string?> folderParentMap,
        IReadOnlyDictionary<string, FolderState[]> childrenByParent,
        Queue<FolderState> ready,
        CancellationToken cancellationToken) {
        while (ready.Count > 0) {
            cancellationToken.ThrowIfCancellationRequested();
            FolderState folder = ready.Dequeue();
            if (folderMap.ContainsKey(folder.Id) || folder.ParentId == null ||
                !folderMap.TryGetValue(folder.ParentId, out string? parent)) {
                continue;
            }
            MapOrdinaryFolder(writer, folder, parent, folderMap, folderParentMap);
            EnqueueChildren(folder.Id, childrenByParent, ready);
        }
    }

    private void MapRecoveredFolder(EmailStorePstWriter writer, FolderState folder,
        IDictionary<string, string> folderMap,
        IDictionary<string, string?> folderParentMap) {
        MapOrdinaryFolder(writer, folder, writer.RootFolderId.Value, folderMap, folderParentMap);
        _diagnostics.Add(EmailDiagnostic.ForStore(
            "EMAIL_STORE_PST_MUTATE_FOLDER_PARENT_RECOVERED",
            "A non-root folder with a missing, self-referencing, or cyclic parent was attached to the destination root.",
            OfficeDiagnosticSeverity.Warning, folder.Id));
    }

    private void MapOrdinaryFolder(EmailStorePstWriter writer, FolderState folder,
        string parent, IDictionary<string, string> folderMap,
        IDictionary<string, string?> folderParentMap) {
        EmailStoreSpecialFolderKind role =
            folder.ClassificationSource == EmailStoreFolderClassificationSource.SourceIdentifier &&
            PstStoreWriterCore.CanAssignUserSpecialFolder(folder.SpecialFolderKind)
                ? folder.SpecialFolderKind
                : EmailStoreSpecialFolderKind.Unknown;
        if (folder.ClassificationSource == EmailStoreFolderClassificationSource.SourceIdentifier &&
            folder.SpecialFolderKind != EmailStoreSpecialFolderKind.Unknown &&
            !PstStoreWriterCore.SupportsSpecialFolderKind(folder.SpecialFolderKind)) {
            _diagnostics.Add(EmailDiagnostic.ForStore(
                "EMAIL_STORE_PST_MUTATE_SPECIAL_FOLDER_UNSUPPORTED",
                "A source-identified special-folder role cannot be authored by the managed PST writer.",
                OfficeDiagnosticSeverity.Warning, folder.Id));
        }
        folderMap[folder.Id] = writer.CopyFolder(folder.Name, parent, folder.ContainerClass, role);
        folderParentMap[folder.Id] = parent;
        if (folder.IsSearchFolder) {
            _diagnostics.Add(EmailDiagnostic.ForStore(
                "EMAIL_STORE_PST_MUTATE_SEARCH_FOLDER_STATIC",
                "A source search folder is retained as a static folder because its dynamic search definition cannot be regenerated.",
                OfficeDiagnosticSeverity.Warning, folder.Id));
        }
    }

    private static void EnqueueChildren(string folderId,
        IReadOnlyDictionary<string, FolderState[]> childrenByParent,
        Queue<FolderState> ready) {
        if (!childrenByParent.TryGetValue(folderId, out FolderState[]? children)) return;
        foreach (FolderState child in children) ready.Enqueue(child);
    }

    private EmailStorePstMutationVerificationReport VerifyStagedPst(string stagingPath,
        IReadOnlyDictionary<string, string> folderMap,
        IReadOnlyDictionary<string, string?> folderParentMap,
        IReadOnlyList<VerificationMapping> mappings,
        CancellationToken cancellationToken) {
        int matchedFolders = 0;
        int mismatchedFolders = 0;
        int failedFolders = 0;
        int unexpectedFolders = 0;
        int matchedItems = 0;
        int mismatchedItems = 0;
        int failedItems = 0;
        bool issuesTruncated = false;
        var issues = new List<EmailStorePstMutationVerificationIssue>();
        var readerOptions = new EmailStoreReaderOptions {
            MaxFolders = _options.MaxFolders,
            MaxItems = _options.MaxItems,
            RetainAttachmentContent = false,
            IncludeAssociatedItems = true,
            IncludeOrphanedItems = true,
            MaxNestedMessageDepth = _options.MaxNestedMessageDepth
        };
        using (EmailStore destination = EmailStore.Open(
            stagingPath, readerOptions, cancellationToken)) {
            var destinationFolders = destination.Folders.ToDictionary(
                folder => folder.Id.Value, StringComparer.Ordinal);
            var expectedDestinationFolderIds = new HashSet<string>(
                folderMap.Values, StringComparer.Ordinal);
            foreach (EmailStoreFolderInfo unexpected in destinationFolders.Values.Where(folder =>
                         !expectedDestinationFolderIds.Contains(folder.Id.Value))) {
                cancellationToken.ThrowIfCancellationRequested();
                unexpectedFolders++;
                AddIssue(issues, ref issuesTruncated,
                    new EmailStorePstMutationVerificationIssue(
                        EmailStorePstMutationVerificationEntity.Folder,
                        string.Empty, unexpected.Id.Value,
                        "EMAIL_STORE_PST_MUTATE_VERIFY_FOLDER_UNEXPECTED",
                        Array.Empty<EmailSemanticDifference>()));
            }
            foreach (FolderState folder in _folders.Values.Where(folder => !folder.Deleted)) {
                cancellationToken.ThrowIfCancellationRequested();
                string destinationId = folderMap[folder.Id];
                if (!destinationFolders.TryGetValue(destinationId, out EmailStoreFolderInfo? actual)) {
                    failedFolders++;
                    AddIssue(issues, ref issuesTruncated,
                        new EmailStorePstMutationVerificationIssue(
                            EmailStorePstMutationVerificationEntity.Folder,
                            folder.Id, destinationId,
                            "EMAIL_STORE_PST_MUTATE_VERIFY_FOLDER_MISSING",
                            Array.Empty<EmailSemanticDifference>()));
                    continue;
                }
                string? expectedParent = folderParentMap[folder.Id];
                bool metadataMatches =
                    string.Equals(actual.Name, folder.Name, StringComparison.Ordinal) &&
                    string.Equals(actual.ParentId?.Value, expectedParent, StringComparison.Ordinal) &&
                    string.Equals(actual.ContainerClass, folder.ContainerClass,
                        StringComparison.OrdinalIgnoreCase);
                bool verifySpecialRole =
                    folder.ClassificationSource == EmailStoreFolderClassificationSource.SourceIdentifier &&
                    PstStoreWriterCore.SupportsSpecialFolderKind(folder.SpecialFolderKind);
                bool specialRoleMatches = !verifySpecialRole ||
                    actual.SpecialFolderKind == folder.SpecialFolderKind &&
                    actual.ClassificationSource == EmailStoreFolderClassificationSource.SourceIdentifier;
                bool matches = metadataMatches && specialRoleMatches;
                if (matches) matchedFolders++;
                else {
                    mismatchedFolders++;
                    AddIssue(issues, ref issuesTruncated,
                        new EmailStorePstMutationVerificationIssue(
                            EmailStorePstMutationVerificationEntity.Folder,
                            folder.Id, destinationId,
                            "EMAIL_STORE_PST_MUTATE_VERIFY_FOLDER_MISMATCH",
                            Array.Empty<EmailSemanticDifference>()));
                }
            }

            var readOptions = new EmailStoreItemReadOptions {
                Parts = EmailStoreItemReadParts.All,
                PreferStreamingAttachmentContent = true
            };
            EmailSemanticComparisonOptions comparisonOptions = _options.VerificationOptions ??
                new EmailSemanticComparisonOptions {
                    MaxNestedMessageDepth = _options.MaxNestedMessageDepth
                };
            foreach (VerificationMapping mapping in mappings) {
                cancellationToken.ThrowIfCancellationRequested();
                try {
                    EmailDocument expected = mapping.Item.Document ??
                        _source!.ReadItem(mapping.Item.Source!, readOptions, cancellationToken).Document;
                    var destinationReference = new EmailStoreItemReference(
                        mapping.DestinationItemId, mapping.DestinationFolderId,
                        mapping.Item.IsAssociated, isOrphaned: false);
                    EmailStoreItem actual = destination.ReadItem(
                        destinationReference, readOptions, cancellationToken);
                    EmailSemanticComparisonReport comparison = PstWriterProjection.Compare(
                        expected, actual.Document, comparisonOptions, cancellationToken);
                    if (comparison.IsMatch) matchedItems++;
                    else {
                        mismatchedItems++;
                        AddIssue(issues, ref issuesTruncated,
                            new EmailStorePstMutationVerificationIssue(
                                EmailStorePstMutationVerificationEntity.Item,
                                mapping.Item.Id, mapping.DestinationItemId,
                                "EMAIL_STORE_PST_MUTATE_VERIFY_ITEM_MISMATCH",
                                comparison.Differences));
                    }
                } catch (Exception exception) when (
                    exception is InvalidDataException || exception is IOException ||
                    exception is NotSupportedException || exception is KeyNotFoundException ||
                    exception is OfficeLimitExceededException { Owner: OfficeLimitOwners.EmailStore } ||
                    exception is OfficeLimitExceededException { Owner: OfficeLimitOwners.Email }) {
                    failedItems++;
                    AddIssue(issues, ref issuesTruncated,
                        new EmailStorePstMutationVerificationIssue(
                            EmailStorePstMutationVerificationEntity.Item,
                            mapping.Item.Id, mapping.DestinationItemId,
                            "EMAIL_STORE_PST_MUTATE_VERIFY_ITEM_FAILED",
                            Array.Empty<EmailSemanticDifference>()));
                }
            }
            _diagnostics.AddRange(destination.Diagnostics);
        }

        if (mismatchedFolders > 0 || failedFolders > 0 || unexpectedFolders > 0) {
            _diagnostics.Add(EmailDiagnostic.ForStore(
                "EMAIL_STORE_PST_MUTATE_VERIFY_FOLDER_FAILED",
                "One or more staged folders did not match the intended hierarchy and metadata.",
                OfficeDiagnosticSeverity.Error, stagingPath));
        }
        if (mismatchedItems > 0 || failedItems > 0) {
            _diagnostics.Add(EmailDiagnostic.ForStore(
                "EMAIL_STORE_PST_MUTATE_VERIFY_ITEM_FAILED",
                "One or more staged items could not be reopened with the intended semantic projection.",
                OfficeDiagnosticSeverity.Error, stagingPath));
        }
        return new EmailStorePstMutationVerificationReport(
            _folders.Values.Count(folder => !folder.Deleted),
            matchedFolders, mismatchedFolders, failedFolders, unexpectedFolders,
            mappings.Count, matchedItems, mismatchedItems, failedItems,
            issues.AsReadOnly(), issuesTruncated);
    }

    private void AddIssue(ICollection<EmailStorePstMutationVerificationIssue> issues,
        ref bool truncated, EmailStorePstMutationVerificationIssue issue) {
        if (issues.Count < _options.MaxVerificationIssues) issues.Add(issue);
        else truncated = true;
    }

    private void FailOnFidelityDiagnostics() {
        CaptureSourceDiagnostics();
        if (_options.LossPolicy != OfficeLossPolicy.Fail) return;
        EmailDiagnostic[] fidelity = _diagnostics.Where(diagnostic =>
            diagnostic.Severity != OfficeDiagnosticSeverity.Information).ToArray();
        if (fidelity.Length > 0) {
            throw new InvalidOperationException(
                string.Concat("The staged PST emitted a fidelity diagnostic and LossPolicy is Fail; ",
                    "the original was not changed. Codes: ",
                    string.Join(", ", fidelity.Select(diagnostic => diagnostic.Code).Distinct(StringComparer.Ordinal))));
        }
    }

    private void CaptureSourceDiagnostics() {
        if (_source == null) return;
        foreach (EmailDiagnostic diagnostic in _source.Diagnostics) {
            if (_diagnostics.Any(existing =>
                existing.Severity == diagnostic.Severity &&
                string.Equals(existing.Code, diagnostic.Code, StringComparison.Ordinal) &&
                string.Equals(existing.Message, diagnostic.Message, StringComparison.Ordinal) &&
                string.Equals(existing.Location, diagnostic.Location, StringComparison.Ordinal))) {
                continue;
            }
            _diagnostics.Add(diagnostic);
        }
    }

    private void EnsureSourceUnchanged() {
        EnsureSourceUnchanged(_sourcePath, _sourceIdentity, _sourceLength,
            _sourceLastWriteTimeUtc);
    }

    private void CopySourceTo(string destinationPath) {
        using (FileStream source = OpenBackupSourceStream(isAsync: false))
        using (var destination = new FileStream(destinationPath, FileMode.CreateNew,
                   FileAccess.Write, FileShare.None, 128 * 1024, FileOptions.SequentialScan)) {
            source.CopyTo(destination, 128 * 1024);
            destination.Flush(flushToDisk: true);
            if (destination.Length != source.Length) {
                throw new IOException("The staged PST backup length does not match the source.");
            }
        }
    }

    private static void EnsureSourceUnchanged(string sourcePath, string sourceIdentity,
        long sourceLength, DateTime sourceLastWriteTimeUtc) {
        if (!string.Equals(sourceIdentity, EmailStorePathIdentity.GetPhysicalIdentityKey(sourcePath),
                StringComparison.Ordinal)) {
            throw new IOException(
                "The source PST identity changed while the mutation transaction was open; the staged rewrite was not committed.");
        }
        var source = new FileInfo(sourcePath);
        if (!source.Exists || source.Length != sourceLength ||
            source.LastWriteTimeUtc != sourceLastWriteTimeUtc) {
            throw new IOException(
                "The source PST changed while the mutation transaction was open; the staged rewrite was not committed.");
        }
    }

    private sealed class VerificationMapping {
        internal VerificationMapping(ItemState item, string destinationFolderId,
            string destinationItemId) {
            Item = item;
            DestinationFolderId = destinationFolderId;
            DestinationItemId = destinationItemId;
        }

        internal ItemState Item { get; }
        internal string DestinationFolderId { get; }
        internal string DestinationItemId { get; }
    }
}
