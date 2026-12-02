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
    private readonly EmailStoreMailboxMigrationOptions _options;
    private readonly List<EmailStoreDiagnostic> _diagnostics = new List<EmailStoreDiagnostic>();
    private readonly string _requestFingerprint;
    private int _nextSourceDiagnostic;
    private bool _reportedSourceError;

    internal ThunderbirdMailboxMigration(string source, string destination, EmailStoreMailboxMigrationOptions options) {
        ArgumentException.ThrowIfNullOrWhiteSpace(source);
        _source = Path.GetFullPath(source);
        _destination = ThunderbirdMigrationPaths.Destination(destination);
        _workspace = ThunderbirdMigrationPaths.Workspace(_destination);
        _options = options;
        _requestFingerprint = EmailHashing.ComputeSha256HexLower(string.Join("\n", new[] {
            ThunderbirdMigrationJournal.Version,
            ThunderbirdMigrationPaths.DestinationFingerprint(_destination),
            ThunderbirdMigrationJournal.Number((int)options.LossPolicy),
            ThunderbirdMigrationJournal.Number(options.MaxItems)
        }));
    }

    private string StagedBundle => Path.Combine(_workspace, ThunderbirdMigrationPaths.BundleName);
    private EmailStoreDiagnosticSeverity LossSeverity => _options.LossPolicy == EmailConversionLossPolicy.Allow
        ? EmailStoreDiagnosticSeverity.Information
        : EmailStoreDiagnosticSeverity.Warning;

    internal EmailStoreMailboxMigrationPlan Plan(CancellationToken cancellationToken) {
        using EmailStoreSession session = EmailStoreSession.Open(_source, cancellationToken: cancellationToken);
        IReadOnlyList<ThunderbirdMailboxFolder> folders = PlanFolders(session, cancellationToken);
        CheckFolderNames(folders);
        CheckDestination();
        return new EmailStoreMailboxMigrationPlan(_source, _destination, _workspace, folders.Count,
            _diagnostics.ToArray());
    }

    internal EmailStoreMailboxMigrationReport Run(IProgress<EmailStoreMailboxMigrationProgress>? progress,
        CancellationToken cancellationToken) {
        using EmailStoreSession session = EmailStoreSession.Open(_source, cancellationToken: cancellationToken);
        IReadOnlyList<ThunderbirdMailboxFolder> folders = PlanFolders(session, cancellationToken);
        bool initialCatalogLoss = HasSourceCatalogLoss(session.Diagnostics);
        var state = new ThunderbirdMigrationCheckpoint {
            HasLoss = CheckFolderNames(folders) || initialCatalogLoss
        };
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
            if (state.InspectedItems > _options.MaxItems)
                throw new InvalidDataException("A migration checkpoint exceeds the requested source item budget.");
            retained.TrimUncommittedTail(state);
            if (state.HasLoss) Add("EMAIL_STORE_MAILBOX_MIGRATION_PRIOR_LOSS",
                "The resumed checkpoint includes reported loss. Earlier item diagnostic codes are in its manifest.",
                LossSeverity);
        } else {
            Initialize(folders, sourceFingerprint, initialCatalogLoss, state, cancellationToken);
        }

        session.SetPstMailboxMigrationFolders(folders.Skip(state.FolderIndex).Select(folder => folder.Info.Key), cancellationToken);
        WriteMailboxes(session, folders, state, progress, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        if (state.HasLoss && _options.LossPolicy == EmailConversionLossPolicy.Block ||
            state.WrittenItems == 0 && state.SkippedItems > 0) {
            Add("EMAIL_STORE_MAILBOX_MIGRATION_LOSS_BLOCKED",
                "The migration did not publish because the loss policy rejected the result or every selected item was skipped.",
                EmailStoreDiagnosticSeverity.Error);
            return Result(state, committed: false, resumed, verification: null);
        }

        FinishManifest(state);
        EmailStoreMailboxMigrationVerification verification = InspectVerification(StagedBundle, cancellationToken, out _);
        if (!verification.IsSuccessful) return Result(state, committed: false, resumed, verification);
        if (session.GetDurableSourceFingerprint(cancellationToken) != sourceFingerprint)
            throw new InvalidDataException("The PST source changed during mailbox migration.");
        cancellationToken.ThrowIfCancellationRequested();
        if (!OfficeFileCommit.TryCommitTemporaryDirectoryIfAbsent(StagedBundle, _destination)) {
            AddDestinationConflict();
            return Result(state, committed: false, resumed, verification);
        }
        RemoveSpentWorkspace();
        return Result(state, committed: true, resumed, verification);
    }

    private IReadOnlyList<ThunderbirdMailboxFolder> PlanFolders(EmailStoreSession session, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        if (session.Format != EmailStoreFormat.Pst) {
            Add("EMAIL_STORE_MAILBOX_MIGRATION_SOURCE_FORMAT",
                "Verified Thunderbird mailbox migration expects an Outlook PST source.",
                EmailStoreDiagnosticSeverity.Error);
            return Array.Empty<ThunderbirdMailboxFolder>();
        }
        IReadOnlyList<EmailStoreFolderInfo> folders = session.Folders;
        AddSourceDiagnostics(session.Diagnostics);
        if (folders.Any(static folder => folder.IsSearchFolder || folder.AssociatedItemCount > 0))
            Add("EMAIL_STORE_MAILBOX_MIGRATION_SEARCH_FOLDERS_EXCLUDED",
            "The mailbox scope excludes virtual Outlook search folders and folder-associated records.",
            EmailStoreDiagnosticSeverity.Information);
        if (EmailStorePathIdentity.IsSameOrDescendant(_destination, _source) ||
            EmailStorePathIdentity.IsSameOrDescendant(_workspace, _source) ||
            EmailStorePathIdentity.IsSameOrDescendant(_source, _workspace)) {
            Add("EMAIL_STORE_MAILBOX_MIGRATION_SOURCE_OVERLAP",
                "The destination and checkpoint workspace must be separate from the source PST.",
                EmailStoreDiagnosticSeverity.Error);
        }
        return ThunderbirdMailboxLayout.Plan(folders);
    }

    private bool CheckFolderNames(IReadOnlyList<ThunderbirdMailboxFolder> folders) {
        bool hasRenames = false;
        foreach (ThunderbirdMailboxFolder folder in folders) {
            if (!folder.IsRenamed) continue;
            hasRenames = true;
            Add(FolderRenamed, "A folder needs a distinct portable name. The manifest retains its original name and destination path.",
                LossSeverity, "folder/" + folder.Info.Id);
        }
        if (hasRenames && _options.LossPolicy == EmailConversionLossPolicy.Block) {
            Add("EMAIL_STORE_MAILBOX_MIGRATION_LOSS_BLOCKED",
                "The loss policy blocks migration because one or more folder names need to change.",
                EmailStoreDiagnosticSeverity.Error);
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
                EmailStoreDiagnosticSeverity.Error);
        } else if (!destination.HasValue && _options.Resume) {
            if (workspace is not FileAttributes checkpoint) {
                Add("EMAIL_STORE_MAILBOX_MIGRATION_CHECKPOINT_MISSING",
                    "No checkpoint or published mailbox exists for this destination.",
                    EmailStoreDiagnosticSeverity.Error);
            } else if (!ThunderbirdMigrationPaths.IsRegularDirectory(checkpoint)) {
                Add("EMAIL_STORE_MAILBOX_MIGRATION_CHECKPOINT_INVALID",
                    "The checkpoint workspace must be a regular directory.",
                    EmailStoreDiagnosticSeverity.Error, _workspace);
            }
        }
        return (destination.HasValue, workspace.HasValue);
    }

    private void AddDestinationConflict() => Add("EMAIL_STORE_MAILBOX_MIGRATION_DESTINATION_EXISTS",
        "Choose a new destination directory. Migration does not replace existing entries.",
        EmailStoreDiagnosticSeverity.Error);

    private bool HasErrors() => _diagnostics.Any(static diagnostic => diagnostic.Severity == EmailStoreDiagnosticSeverity.Error);

    private void Initialize(IReadOnlyList<ThunderbirdMailboxFolder> folders, string sourceFingerprint, bool initialCatalogLoss,
        ThunderbirdMigrationCheckpoint state, CancellationToken cancellationToken) {
        string preparing = OfficeTemporaryDirectory.Create(".officeimo-mailbox-preparing-", Path.GetDirectoryName(_workspace));
        string bundle = Path.Combine(preparing, ThunderbirdMigrationPaths.BundleName);
        try {
            Directory.Move(OfficeTemporaryDirectory.Create("bundle-", preparing), bundle);
            Directory.CreateDirectory(Path.Combine(bundle, ThunderbirdMigrationPaths.LocalFolders));
            var folderByPath = folders.ToDictionary(static folder => folder.RelativePath,
                static folder => folder.Info.Id, StringComparer.Ordinal);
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
                    journal.Append("folder", ThunderbirdMigrationJournal.Encode(folder.Info.Id),
                        ThunderbirdMigrationJournal.Encode(parent), ThunderbirdMigrationJournal.Encode(folder.RelativePath),
                        folder.DeclaredItemCount is int declaredItemCount ? ThunderbirdMigrationJournal.Number(declaredItemCount) : "-",
                        ThunderbirdMigrationJournal.Encode(folder.Info.Name));
                }
                for (int index = 0; index < folders.Count; index++) {
                    if (folders[index].IsRenamed)
                        journal.Append("note", ThunderbirdMigrationJournal.Number(index), FolderRenamed, "1");
                }
                foreach (EmailStoreDiagnostic diagnostic in _diagnostics.Where(static diagnostic => diagnostic.Code != FolderRenamed)) {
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
                        EmailStoreDiagnosticSeverity.Warning, preparing);
                }
            }
        }
    }

    private EmailStoreMailboxMigrationReport ReconcilePublication(string sourceFingerprint,
        IReadOnlyList<ThunderbirdMailboxFolder> folders, CancellationToken cancellationToken) {
        EmailStoreMailboxMigrationVerification verification = InspectVerification(
            _destination, cancellationToken, out ThunderbirdMigrationBundle? published);
        if (published == null) return Result(new ThunderbirdMigrationCheckpoint(), false, true, verification);
        MatchRequest(published, sourceFingerprint, folders);
        var state = new ThunderbirdMigrationCheckpoint {
            InspectedItems = published.InspectedItems,
            WrittenItems = published.ItemCount,
            HasLoss = published.HasLoss
        };
        if (ThunderbirdMigrationPaths.Exists(_workspace)) RemoveSpentWorkspace(published);
        return Result(state, true, true, verification);
    }

    private void MatchRequest(ThunderbirdMigrationBundle bundle, string sourceFingerprint,
        IReadOnlyList<ThunderbirdMailboxFolder> folders) {
        if (sourceFingerprint != bundle.SourceFingerprint || _requestFingerprint != bundle.RequestFingerprint)
            throw new InvalidDataException("The mailbox checkpoint or publication belongs to a different source, destination, or migration policy.");
        bundle.MatchPlan(folders);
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
                    if (previous.FolderIndex != published.FolderCount || previous.InspectedItems != published.InspectedItems ||
                        previous.WrittenItems != published.ItemCount || previous.HasLoss != published.HasLoss) return;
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
                EmailStoreDiagnosticSeverity.Warning);
        }
    }

    internal static EmailStoreMailboxMigrationVerification VerifyPublished(string destination,
        CancellationToken cancellationToken) => InspectVerification(
            ThunderbirdMigrationPaths.Destination(destination), cancellationToken, out _);

    private static EmailStoreMailboxMigrationVerification InspectVerification(string bundle,
        CancellationToken cancellationToken, out ThunderbirdMigrationBundle? verified) {
        try {
            verified = ThunderbirdMigrationBundle.Inspect(bundle, cancellationToken);
            return new EmailStoreMailboxMigrationVerification(verified.FolderCount, verified.ItemCount,
                verified.AttachmentCount, Array.Empty<EmailStoreDiagnostic>());
        } catch (Exception exception) when (exception is InvalidDataException or IOException or
            UnauthorizedAccessException or FormatException or ArgumentException or OverflowException or EmailLimitExceededException) {
            verified = null;
            return new EmailStoreMailboxMigrationVerification(0, 0, 0, new[] {
                new EmailStoreDiagnostic("EMAIL_STORE_MAILBOX_MIGRATION_VERIFICATION_FAILED",
                    exception.Message, EmailStoreDiagnosticSeverity.Error, bundle)
            });
        }
    }

    private void AddSourceDiagnostics(IReadOnlyList<EmailStoreDiagnostic> diagnostics) {
        // The PST session appends diagnostics. The report already sampled the prefix during planning.
        for (; _nextSourceDiagnostic < diagnostics.Count; _nextSourceDiagnostic++) {
            bool reportFull = _diagnostics.Count >= ReportDiagnosticLimit;
            if (reportFull && _reportedSourceError) return;
            EmailStoreDiagnostic diagnostic = diagnostics[_nextSourceDiagnostic];
            bool isError = diagnostic.Severity == EmailStoreDiagnosticSeverity.Error;
            if (reportFull && !isError) continue;
            _diagnostics.Add(diagnostic);
            _reportedSourceError |= isError;
        }
    }

    private void Add(string code, string message, EmailStoreDiagnosticSeverity severity, string? location = null) {
        if (_diagnostics.Count < ReportDiagnosticLimit || severity == EmailStoreDiagnosticSeverity.Error)
            _diagnostics.Add(new EmailStoreDiagnostic(code, message, severity, location));
    }

    private EmailStoreMailboxMigrationReport Result(ThunderbirdMigrationCheckpoint state, bool committed,
        bool resumed, EmailStoreMailboxMigrationVerification? verification) =>
        new EmailStoreMailboxMigrationReport(_destination, _workspace, committed, resumed, state.InspectedItems,
            state.WrittenItems, state.SkippedItems, state.HasLoss, verification, _diagnostics.ToArray());
}
