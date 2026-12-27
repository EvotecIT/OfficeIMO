using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.IO;
using OfficeIMO.Email;

namespace OfficeIMO.Email.Store;

internal sealed partial class ThunderbirdMailboxMigration {
    private const int ReportDiagnosticLimit = 256;
    private const string FolderRenamed = "EMAIL_STORE_MAILBOX_MIGRATION_FOLDER_RENAMED";
    private readonly string _source;
    private readonly string _destination;
    private readonly string _workspace;
    private readonly EmailStoreThunderbirdMigrationOptions _options;
    private readonly List<EmailDiagnostic> _diagnostics = new List<EmailDiagnostic>();
    private readonly string _requestFingerprint;
    private int _nextSourceDiagnostic;
    private bool _reportedSourceError;
    private bool _reportedSignatureRemoval;

    internal ThunderbirdMailboxMigration(string source, string destination, EmailStoreThunderbirdMigrationOptions options) {
        ArgumentException.ThrowIfNullOrWhiteSpace(source);
        _source = Path.GetFullPath(source);
        _destination = ThunderbirdMigrationPaths.Destination(destination);
        _workspace = ThunderbirdMigrationPaths.Workspace(_destination);
        _options = options;
        _requestFingerprint = EmailHashing.ComputeSha256HexLower(string.Join("\n", new[] {
            ThunderbirdMigrationJournal.Version,
            ThunderbirdMigrationPaths.DestinationFingerprint(_destination),
            // Bundles and checkpoints written before 4.0 hold 0 for blocking and 1 for reporting a loss.
            // A run that may have removed transport signatures cannot go on under a Fail that the caller set.
            options.LossPolicy != OfficeLossPolicy.Fail ? "1" : options.HasLossPolicy ? "2" : "0",
            ThunderbirdMigrationJournal.Number(options.MaxItems)
        }));
    }

    private string StagedBundle => Path.Combine(_workspace, ThunderbirdMigrationPaths.BundleName);

    internal EmailStoreThunderbirdMigrationPlan Plan(CancellationToken cancellationToken) {
        using EmailStore session = EmailStore.Open(_source, cancellationToken: cancellationToken);
        IReadOnlyList<ThunderbirdMailboxFolder> folders = PlanFolders(session, cancellationToken);
        CheckFolderNames(folders);
        CheckDestination();
        return new EmailStoreThunderbirdMigrationPlan(_source, _destination, _workspace, folders.Count,
            _diagnostics.ToArray());
    }

    internal EmailStoreThunderbirdMigrationReport Run(CancellationToken cancellationToken) {
        using EmailStore session = EmailStore.Open(_source, cancellationToken: cancellationToken);
        IReadOnlyList<ThunderbirdMailboxFolder> folders = PlanFolders(session, cancellationToken);
        bool initialCatalogLoss = HasSourceCatalogLoss(session.Diagnostics);
        var state = new ThunderbirdMigrationCheckpoint {
            HasLoss = CheckFolderNames(folders) || initialCatalogLoss
        };
        state.HasBlockingLoss = state.HasLoss;
        CheckDestination();
        if (HasErrors()) return Result(state, committed: false, resumed: false, verification: null);

        Directory.CreateDirectory(Path.GetDirectoryName(_destination)!);
        cancellationToken.ThrowIfCancellationRequested();
        using OfficeFileCommitClaim claim = OfficeFileCommitClaim.Acquire(_destination);
        CheckDestination();
        if (HasErrors()) return Result(state, committed: false, resumed: false, verification: null);
        string sourceFingerprint = session.GetDurableSourceFingerprint(cancellationToken);
        var (published, resumed) = CheckDestination();
        if (HasErrors()) return Result(state, committed: false, resumed: false, verification: null);
        if (published) {
            return ReconcilePublication(sourceFingerprint, folders, cancellationToken);
        }

        if (resumed) {
            ThunderbirdMigrationPaths.RequireDirectory(_workspace);
            state = ThunderbirdMigrationCheckpoint.Read(_workspace);
            ThunderbirdMigrationBundle retained = ThunderbirdMigrationBundle.Inspect(
                StagedBundle, cancellationToken, state);
            MatchRequest(retained, sourceFingerprint, folders);
            if (state.ItemsScanned > _options.MaxItems)
                throw new OfficeLimitExceededException(OfficeLimitOwners.EmailStore, "MaxItems", _options.MaxItems, message: "A migration checkpoint exceeds the requested source item budget.");
            retained.TrimUncommittedTail(state);
            state.HasBlockingLoss = retained.HasItemLoss || state.HasLoss && !retained.HasRemovedSignatures;
            if (state.HasBlockingLoss) Add("EMAIL_STORE_MAILBOX_MIGRATION_PRIOR_LOSS",
                "The resumed checkpoint includes reported loss. Earlier item diagnostic codes are in its manifest.",
                OfficeDiagnosticSeverity.Warning);
            ReportEarlierSignatureRemoval(retained);
        } else {
            Initialize(folders, sourceFingerprint, initialCatalogLoss, state, cancellationToken);
        }

        session.SetPstMailboxMigrationFolders(folders.Skip(state.FolderIndex).Select(folder => folder.Info.Id), cancellationToken);
        WriteMailboxes(session, folders, state, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        if (state.HasBlockingLoss && _options.LossPolicy == OfficeLossPolicy.Fail ||
            state.ItemsWritten == 0 && state.ItemsSkipped > 0) {
            Add("EMAIL_STORE_MAILBOX_MIGRATION_LOSS_BLOCKED",
                "The migration did not publish because the loss policy rejected the result or every selected item was skipped.",
                OfficeDiagnosticSeverity.Error);
            return Result(state, committed: false, resumed, verification: null);
        }

        FinishManifest(state);
        EmailStoreThunderbirdMigrationVerification verification = InspectVerification(StagedBundle, cancellationToken, out _);
        if (!verification.IsSuccessful) return Result(state, committed: false, resumed, verification);
        if (session.GetDurableSourceFingerprint(cancellationToken) != sourceFingerprint)
            throw new InvalidDataException("The PST source changed during mailbox migration.");
        cancellationToken.ThrowIfCancellationRequested();
        if (!OfficeFileCommit.TryCommitTemporaryDirectoryIfAbsent(StagedBundle, _destination)) {
            AddDestinationConflict();
            return Result(state, committed: false, resumed, verification);
        }
        RemoveSpentWorkspace();
        ReportProgress(OfficeProgressStage.Completed, state);
        return Result(state, committed: true, resumed, verification);
    }

    private IReadOnlyList<ThunderbirdMailboxFolder> PlanFolders(EmailStore session, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        if (session.Format != EmailStoreFormat.Pst) {
            Add("EMAIL_STORE_MAILBOX_MIGRATION_SOURCE_FORMAT",
                "Verified Thunderbird mailbox migration expects an Outlook PST source.",
                OfficeDiagnosticSeverity.Error);
            return Array.Empty<ThunderbirdMailboxFolder>();
        }
        IReadOnlyList<EmailStoreFolderInfo> folders = session.Folders;
        AddSourceDiagnostics(session.Diagnostics);
        if (folders.Any(static folder => folder.IsSearchFolder || folder.AssociatedItemCount > 0))
            Add("EMAIL_STORE_MAILBOX_MIGRATION_SEARCH_FOLDERS_EXCLUDED",
            "The mailbox scope excludes virtual Outlook search folders and folder-associated records.",
            OfficeDiagnosticSeverity.Information);
        if (EmailStorePathIdentity.IsSameOrDescendant(_destination, _source) ||
            EmailStorePathIdentity.IsSameOrDescendant(_workspace, _source) ||
            EmailStorePathIdentity.IsSameOrDescendant(_source, _workspace)) {
            Add("EMAIL_STORE_MAILBOX_MIGRATION_SOURCE_OVERLAP",
                "The destination and checkpoint workspace must be separate from the source PST.",
                OfficeDiagnosticSeverity.Error);
        }
        return ThunderbirdMailboxLayout.Plan(folders);
    }

    private bool CheckFolderNames(IReadOnlyList<ThunderbirdMailboxFolder> folders) {
        bool hasRenames = false;
        foreach (ThunderbirdMailboxFolder folder in folders) {
            if (!folder.IsRenamed) continue;
            hasRenames = true;
            Add(FolderRenamed, "A folder needs a distinct portable name. The manifest retains its original name and destination path.",
                OfficeDiagnosticSeverity.Warning, "folder/" + folder.Info.Id.Value);
        }
        if (hasRenames && _options.LossPolicy == OfficeLossPolicy.Fail) {
            Add("EMAIL_STORE_MAILBOX_MIGRATION_LOSS_BLOCKED",
                "The loss policy blocks migration because one or more folder names need to change.",
                OfficeDiagnosticSeverity.Error);
        }
        return hasRenames;
    }

    private (bool Published, bool HasWorkspace) CheckDestination() {
        FileAttributes? destination = ThunderbirdMigrationPaths.GetEntryAttributes(_destination);
        FileAttributes? workspace = ThunderbirdMigrationPaths.GetEntryAttributes(_workspace);
        if (destination is FileAttributes published && (!_options.Resume || !ThunderbirdMigrationPaths.IsRegularDirectory(published))) {
            AddDestinationConflict();
        } else if (workspace.HasValue && !_options.Resume) {
            Add("EMAIL_STORE_MAILBOX_MIGRATION_CHECKPOINT_EXISTS",
                "A checkpoint exists for this destination. Use resume to continue its migration.",
                OfficeDiagnosticSeverity.Error);
        } else if (!destination.HasValue && _options.Resume) {
            if (workspace is not FileAttributes checkpoint) {
                Add("EMAIL_STORE_MAILBOX_MIGRATION_CHECKPOINT_MISSING",
                    "No checkpoint or published mailbox exists for this destination.",
                    OfficeDiagnosticSeverity.Error);
            } else if (!ThunderbirdMigrationPaths.IsRegularDirectory(checkpoint)) {
                Add("EMAIL_STORE_MAILBOX_MIGRATION_CHECKPOINT_INVALID",
                    "The checkpoint workspace must be a regular directory.",
                    OfficeDiagnosticSeverity.Error, _workspace);
            }
        }
        return (destination.HasValue, workspace.HasValue);
    }

    private void AddDestinationConflict() => Add("EMAIL_STORE_MAILBOX_MIGRATION_DESTINATION_EXISTS",
        "Choose a new destination directory. Migration does not replace existing entries.",
        OfficeDiagnosticSeverity.Error);

    private bool HasErrors() => _diagnostics.Any(static diagnostic => diagnostic.Severity == OfficeDiagnosticSeverity.Error);

    private void Initialize(IReadOnlyList<ThunderbirdMailboxFolder> folders, string sourceFingerprint, bool initialCatalogLoss,
        ThunderbirdMigrationCheckpoint state, CancellationToken cancellationToken) {
        string preparing = OfficeTemporaryDirectory.Create(".officeimo-mailbox-preparing-", Path.GetDirectoryName(_workspace));
        string bundle = Path.Combine(preparing, ThunderbirdMigrationPaths.BundleName);
        try {
            Directory.Move(OfficeTemporaryDirectory.Create("bundle-", preparing), bundle);
            Directory.CreateDirectory(Path.Combine(bundle, ThunderbirdMigrationPaths.LocalFolders));
            var folderByPath = folders.ToDictionary(static folder => folder.RelativePath,
                static folder => folder.Info.Id.Value, StringComparer.Ordinal);
            using (var journal = new ThunderbirdMigrationJournal(Path.Combine(bundle, ThunderbirdMigrationJournal.FileName),
                       false, ThunderbirdMigrationJournal.InitialHash)) {
                journal.Append(ThunderbirdMigrationJournal.Version, sourceFingerprint, _requestFingerprint,
                    ThunderbirdMigrationJournal.Number(folders.Count));
                foreach (ThunderbirdMailboxFolder folder in folders) {
                    cancellationToken.ThrowIfCancellationRequested();
                    string file = ThunderbirdMigrationPaths.ResolveMailbox(bundle, folder.RelativePath);
                    Directory.CreateDirectory(Path.GetDirectoryName(file)!);
                    using (var mailbox = new FileStream(file, FileMode.CreateNew, FileAccess.Write, FileShare.Read))
                        mailbox.Flush(flushToDisk: true);
                    int separator = folder.RelativePath.LastIndexOf('/');
                    string? parent = separator < 0 ? null : folderByPath[folder.RelativePath.Substring(0, separator - 4)];
                    journal.Append("folder", ThunderbirdMigrationJournal.Encode(folder.Info.Id.Value),
                        ThunderbirdMigrationJournal.Encode(parent), ThunderbirdMigrationJournal.Encode(folder.RelativePath),
                        folder.DeclaredItemCount is int declaredItemCount ? ThunderbirdMigrationJournal.Number(declaredItemCount) : "-",
                        ThunderbirdMigrationJournal.Encode(folder.Info.Name));
                }
                for (int index = 0; index < folders.Count; index++) {
                    if (folders[index].IsRenamed)
                        journal.Append("note", ThunderbirdMigrationJournal.Number(index), FolderRenamed, "1");
                }
                foreach (EmailDiagnostic diagnostic in _diagnostics.Where(static diagnostic => diagnostic.Code != FolderRenamed)) {
                    journal.Append("note", "-", diagnostic.Code, diagnostic.IndicatesIncompleteCatalog ? "1" : "0");
                }
                if (initialCatalogLoss) RecordCatalogLoss(journal, state);
                journal.Checkpoint(state);
            }
            state.Save(preparing);
            cancellationToken.ThrowIfCancellationRequested();
            if (!OfficeFileCommit.TryCommitTemporaryDirectoryIfAbsent(preparing, _workspace))
                throw new IOException("Another entry appeared at the mailbox migration checkpoint path.");
        } finally {
            if (Directory.Exists(preparing)) {
                try { Directory.Delete(preparing, recursive: true); }
                catch (Exception exception) when (exception is IOException or UnauthorizedAccessException) {
                    Add("EMAIL_STORE_MAILBOX_MIGRATION_PREPARATION_RETAINED",
                        "The incomplete preparation directory could not be removed.",
                        OfficeDiagnosticSeverity.Warning, preparing);
                }
            }
        }
    }

    private EmailStoreThunderbirdMigrationReport ReconcilePublication(string sourceFingerprint,
        IReadOnlyList<ThunderbirdMailboxFolder> folders, CancellationToken cancellationToken) {
        EmailStoreThunderbirdMigrationVerification verification = InspectVerification(
            _destination, cancellationToken, out ThunderbirdMigrationBundle? published);
        if (published == null) return Result(new ThunderbirdMigrationCheckpoint(), false, true, verification);
        MatchRequest(published, sourceFingerprint, folders);
        ReportEarlierSignatureRemoval(published);
        var state = new ThunderbirdMigrationCheckpoint {
            ItemsScanned = published.ItemsScanned,
            ItemsWritten = published.ItemCount,
            HasLoss = published.HasLoss
        };
        if (ThunderbirdMigrationPaths.Exists(_workspace)) RemoveSpentWorkspace(published);
        return Result(state, true, true, verification);
    }

    private void MatchRequest(ThunderbirdMigrationBundle bundle, string sourceFingerprint,
        IReadOnlyList<ThunderbirdMailboxFolder> folders) {
        if (sourceFingerprint != bundle.SourceFingerprint)
            throw new InvalidDataException("The mailbox checkpoint or publication belongs to a different source.");
        if (_requestFingerprint != bundle.RequestFingerprint)
            throw new InvalidDataException("The mailbox checkpoint or publication was made for another destination, LossPolicy or MaxItems. " +
                "One that version 4.0 made with LossPolicy set to Fail cannot be continued with that setting. Start again with a new destination.");
        bundle.MatchPlan(folders);
    }

    private void ReportEarlierSignatureRemoval(ThunderbirdMigrationBundle bundle) {
        if (!bundle.HasRemovedSignatures) return;
        _reportedSignatureRemoval = true;
        _diagnostics.Add(EmailDiagnostic.ForStore(EmailTransportIntegrity.Code,
            "An earlier run removed transport signatures that no longer match the message. The manifest lists the messages.",
            OfficeDiagnosticSeverity.Warning));
    }

    private void RemoveSpentWorkspace(ThunderbirdMigrationBundle? published = null) {
        try {
            ThunderbirdMigrationPaths.RequireDirectory(_workspace);
            if (published != null && ThunderbirdMigrationPaths.Exists(StagedBundle)) return;
            string stateFile = Path.Combine(_workspace, ThunderbirdMigrationCheckpoint.FileName);
            bool hasCheckpoint = ThunderbirdMigrationPaths.Exists(stateFile);
            if (hasCheckpoint) {
                ThunderbirdMigrationPaths.RequireFile(stateFile);
                if (published != null) {
                    ThunderbirdMigrationCheckpoint previous = ThunderbirdMigrationCheckpoint.Read(_workspace);
                    if (previous.FolderIndex != published.FolderCount || previous.ItemsScanned != published.ItemsScanned ||
                        previous.ItemsWritten != published.ItemCount || previous.HasLoss != published.HasLoss) return;
                }
            }
            string stagingFile = Path.Combine(_workspace, ThunderbirdMigrationCheckpoint.StagingFileName);
            if (Directory.EnumerateFileSystemEntries(_workspace).Any(entry => entry != stateFile && entry != stagingFile))
                throw new IOException("The checkpoint workspace contains additional entries.");
            ThunderbirdMigrationCheckpoint.RemovePendingFile(_workspace);
            if (hasCheckpoint) File.Delete(stateFile);
            Directory.Delete(_workspace);
        } catch (Exception exception) when (exception is InvalidDataException or IOException or UnauthorizedAccessException) {
            Add("EMAIL_STORE_MAILBOX_MIGRATION_CHECKPOINT_RETAINED",
                "The mailbox was published, but its remaining checkpoint workspace could not be removed.",
                OfficeDiagnosticSeverity.Warning);
        }
    }

    internal static EmailStoreThunderbirdMigrationVerification VerifyPublished(string destination,
        CancellationToken cancellationToken) => InspectVerification(
            ThunderbirdMigrationPaths.Destination(destination), cancellationToken, out _);

    private static EmailStoreThunderbirdMigrationVerification InspectVerification(string bundle,
        CancellationToken cancellationToken, out ThunderbirdMigrationBundle? verified) {
        try {
            verified = ThunderbirdMigrationBundle.Inspect(bundle, cancellationToken);
            return new EmailStoreThunderbirdMigrationVerification(verified.FolderCount, verified.ItemCount,
                verified.AttachmentCount, Array.Empty<EmailDiagnostic>());
        } catch (Exception exception) when (exception is InvalidDataException or IOException or
            UnauthorizedAccessException or FormatException or ArgumentException or OverflowException or OfficeLimitExceededException { Owner: OfficeLimitOwners.Email }) {
            verified = null;
            return new EmailStoreThunderbirdMigrationVerification(0, 0, 0, new[] {
                EmailDiagnostic.ForStore("EMAIL_STORE_MAILBOX_MIGRATION_VERIFICATION_FAILED",
                    exception.Message, OfficeDiagnosticSeverity.Error, bundle)
            });
        }
    }

    private void AddSourceDiagnostics(IReadOnlyList<EmailDiagnostic> diagnostics) {
        // The PST session appends diagnostics. The report already sampled the prefix during planning.
        for (; _nextSourceDiagnostic < diagnostics.Count; _nextSourceDiagnostic++) {
            bool reportFull = _diagnostics.Count >= ReportDiagnosticLimit;
            if (reportFull && _reportedSourceError) return;
            EmailDiagnostic diagnostic = diagnostics[_nextSourceDiagnostic];
            bool isError = diagnostic.Severity == OfficeDiagnosticSeverity.Error;
            if (reportFull && !isError) continue;
            _diagnostics.Add(diagnostic);
            _reportedSourceError |= isError;
        }
    }

    private void Add(string code, string message, OfficeDiagnosticSeverity severity, string? location = null) {
        if (_diagnostics.Count < ReportDiagnosticLimit || severity == OfficeDiagnosticSeverity.Error)
            _diagnostics.Add(EmailDiagnostic.ForStore(code, message, severity, location));
    }

    private EmailStoreThunderbirdMigrationReport Result(ThunderbirdMigrationCheckpoint state, bool committed,
        bool resumed, EmailStoreThunderbirdMigrationVerification? verification) =>
        new EmailStoreThunderbirdMigrationReport(_destination, _workspace, committed, resumed, state.ItemsScanned,
            state.ItemsWritten, state.ItemsSkipped, state.HasLoss, verification, _diagnostics.ToArray());
}
