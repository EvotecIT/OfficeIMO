using OfficeIMO.Core.Internal;
using OfficeIMO.Email;
using System.Security.Cryptography;

namespace OfficeIMO.Email.Store;

internal sealed class EmailStorePstMerger {
    private readonly EmailStoreMergeSource[] _sources;
    private readonly string _destination;
    private readonly EmailStorePstMergeOptions _options;
    private readonly EmailSemanticComparisonOptions _deduplicationOptions;
    private readonly CancellationToken _cancellationToken;
    private readonly List<EmailDiagnostic> _diagnostics = new List<EmailDiagnostic>();
    private readonly List<EmailStoreMergeSourceReport> _sourceReports = new List<EmailStoreMergeSourceReport>();
    private readonly Dictionary<string, DestinationFolder> _mergedFolders =
        new Dictionary<string, DestinationFolder>(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<EmailStoreSpecialFolderKind, string?> _folderRoleCandidates =
        new Dictionary<EmailStoreSpecialFolderKind, string?>();
    private readonly HashSet<string> _sourceRootNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
    // The first conversion ordinal each source wrote. Ordinals grow in source order.
    private readonly int[] _firstOrdinals;
    private bool _diagnosticsTruncated;
    private int _inspected;
    private int _written;
    private int _duplicates;
    private int _skipped;
    private int _retries;

    internal EmailStorePstMerger(IEnumerable<EmailStoreMergeSource> sources, string destinationPath,
        EmailStorePstMergeOptions options, CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(sources);
        _sources = sources.ToArray();
        if (_sources.Length == 0) throw new ArgumentException("At least one merge source is required.", nameof(sources));
        if (_sources.Any(source => source == null)) throw new ArgumentException("A merge source cannot be null.", nameof(sources));
        _firstOrdinals = new int[_sources.Length];
        _destination = Path.GetFullPath(destinationPath);
        _options = options;
        _deduplicationOptions = options.ResolveDeduplicationOptions();
        _cancellationToken = cancellationToken;
        foreach (EmailStoreMergeSource source in _sources) {
            if (EmailStorePathIdentity.AreEquivalent(source.Path, _destination)) {
                throw new InvalidOperationException("A merge source cannot also be the destination PST.");
            }
            if (Directory.Exists(source.Path) &&
                EmailStorePathIdentity.IsSameOrDescendant(_destination, source.Path)) {
                throw new InvalidOperationException(
                    "The destination PST cannot be created inside a mailbox-directory source.");
            }
        }
    }

    internal EmailStorePstMergeReport Run() {
        if (_options.FileConflict == OfficeFileConflictPolicy.Fail && File.Exists(_destination))
            throw new IOException("The destination PST already exists and FileConflict is Fail.");

        string stagingPath = OfficeFileCommit.CreateStagingPath(_destination);
        try {
            return WriteVerifyAndCommit(stagingPath);
        } finally {
            OfficeFileCommit.DeleteIfExists(stagingPath);
        }
    }

    private EmailStorePstMergeReport WriteVerifyAndCommit(string stagingPath) {
        var writerOptions = new EmailStorePstWriterOptions {
            DisplayName = _options.DisplayName,
            FileConflict = OfficeFileConflictPolicy.Fail,
            // The merge decides about loss itself, with the finished report, before it publishes the PST.
            LossPolicy = OfficeLossPolicy.Report,
            MaxOutputBytes = _options.MaxOutputBytes,
            MaxFolders = _options.MaxFolders,
            MaxItems = _options.MaxItems,
            MaxNestedMessageDepth = _options.MaxNestedMessageDepth,
            MaxIndexRecordsInMemory = _options.MaxIndexRecordsInMemory,
            KeepCheckpoint = false,
            MaxDiagnostics = _options.MaxDiagnostics
        };
        using var writer = EmailStorePstWriter.Create(stagingPath, writerOptions);
        using EmailSemanticDedupIndex? deduplication = _options.Deduplicate
            ? new EmailSemanticDedupIndex(stagingPath)
            : null;
        using var mappings = new PstConversionMappingJournal(stagingPath, includeSourceFingerprint: true);
        EmailSemanticComparisonOptions verificationOptions =
            EmailStore.CreatePrivateVerificationOptions(_options.MaxNestedMessageDepth);

        for (int sourceIndex = 0; sourceIndex < _sources.Length; sourceIndex++) {
            _cancellationToken.ThrowIfCancellationRequested();
            if (_inspected == _options.MaxItems) {
                _sourceReports.Add(new EmailStoreMergeSourceReport(_sources[sourceIndex].Path,
                    EmailStoreFormat.Unknown, 0, 0, 0, 0, 0, 0, completed: false, wasTruncated: true));
                continue;
            }
            ProcessSource(writer, deduplication, mappings, verificationOptions, sourceIndex);
        }
        if (_sourceReports.Any(source => source.WasTruncated)) {
            AddDiagnostic(EmailDiagnostic.ForStore("EMAIL_STORE_PST_MERGE_ITEM_LIMIT",
                "The merge reached MaxItems before it could verify enumeration of every source.", OfficeDiagnosticSeverity.Warning, null,
                OfficeConversionLossKind.Failure, operation: "PST merge", limitName: nameof(_options.MaxItems), maximumValue: _options.MaxItems,
                suggestedAction: "Increase the item budget to inspect the remaining sources."));
        }

        IReadOnlyDictionary<EmailStoreSpecialFolderKind, string> expectedFolderRoles = ConfigureMergedFolderRoles(writer);
        ReportProgress(OfficeProgressStage.Saving, Math.Max(0, _sources.Length - 1));
        EmailStorePstWriteReport writeReport = writer.Complete(_cancellationToken);
        foreach (EmailDiagnostic diagnostic in writeReport.WriterDiagnostics) AddDiagnostic(diagnostic);
        var verificationDiagnostics = new List<EmailDiagnostic>();
        using var sourceItems = new MergedSourceItems(this, verificationOptions);
        EmailStorePstVerificationReport verification = EmailStore.VerifyStagedPst(writeReport,
            mappings, verificationOptions, _options.MaxDiagnostics, verificationDiagnostics, _cancellationToken,
            expectedFolderRoles: expectedFolderRoles,
            readSourceItem: sourceItems.Read,
            sourceReadBounds: _sources.Select(source => source.ReaderOptions ?? EmailStoreReaderOptions.Defaults));
        foreach (EmailDiagnostic diagnostic in verificationDiagnostics) AddDiagnostic(diagnostic);
        // Readable semantic differences are reported as fidelity loss. Publication requires readable items and folder roles.
        if (verification.FailedItems != 0 || verification.FailedFolderRoles != 0)
            throw new InvalidDataException("The staged PST merge could not verify its written items or default-folder roles.");
        var report = new EmailStorePstMergeReport(writeReport.WithDestination(_destination), _sourceReports.AsReadOnly(),
            _inspected, _written, _duplicates, _skipped, _retries,
            _diagnostics.AsReadOnly(), _diagnosticsTruncated || writeReport.DiagnosticsTruncated, verification);
        // Leaving out a duplicate is what Deduplicate asks for, so it never stops a merge.
        if (_options.LossPolicy == OfficeLossPolicy.Fail && report.Diagnostics.FirstOrDefault(static diagnostic =>
                diagnostic.LossKind != OfficeConversionLossKind.None && diagnostic.Code != EmailStorePstMergeReport.DuplicatesOmitted) is { } loss)
            throw new OfficeConversionException(string.Concat("The merge reported a loss and LossPolicy is Fail, so no PST was written. ",
                loss.Code, ": ", loss.Message, " Set LossPolicy to Report to keep the result and its loss report."), report);
        EmailStore.PublishStagedPst(stagingPath, _destination, _options.FileConflict == OfficeFileConflictPolicy.Replace, _cancellationToken);
        ReportProgress(OfficeProgressStage.Completed, Math.Max(0, _sources.Length - 1));
        return report;
    }

    private void ProcessSource(EmailStorePstWriter writer, EmailSemanticDedupIndex? deduplication,
        PstConversionMappingJournal mappings, EmailSemanticComparisonOptions verificationOptions,
        int sourceIndex) {
        EmailStoreMergeSource source = _sources[sourceIndex];
        int inspectedBefore = _inspected;
        int writtenBefore = _written;
        int duplicateBefore = _duplicates;
        int skippedBefore = _skipped;
        int retriesBefore = _retries;
        _firstOrdinals[sourceIndex] = _written + 1;
        EmailStoreFormat format = EmailStoreFormat.Unknown;
        int folderCount = 0;
        bool completed = false;
        bool truncated = false;
        bool destinationWriteInProgress = false;
        bool sourceCheckInProgress = false;
        ReportProgress(OfficeProgressStage.Rendering, sourceIndex);
        try {
            using EmailStore session = OpenWithRetry(source);
            format = session.Format;
            folderCount = session.Folders.Count;
            ReportProgress(OfficeProgressStage.Rendering, sourceIndex);
            // A writer limit while adding folders stops the merge; it is not a source that can be skipped.
            destinationWriteInProgress = true;
            Dictionary<string, string> folderMap = CreateFolderMap(writer, session, source, sourceIndex);
            destinationWriteInProgress = false;
            CollectFolderRoleCandidates(session, folderMap);
            ReportProgress(OfficeProgressStage.Rendering, sourceIndex);
            int remaining = _options.MaxItems - _inspected;
            var enumeration = _options.Scope.ToEnumeration(remaining == int.MaxValue ? int.MaxValue : remaining + 1);
            var readOptions = new EmailStoreItemReadOptions {
                Parts = EmailStoreItemReadParts.All,
                PreferStreamingAttachmentContent = true
            };
            IDisposable itemStream = session.BeginItemStream(_cancellationToken);
            try {
                foreach (EmailStoreItemReference reference in session.EnumerateItems(
                    enumeration, _cancellationToken)) {
                    _cancellationToken.ThrowIfCancellationRequested();
                    if (_inspected == _options.MaxItems) {
                        truncated = true;
                        break;
                    }
                    _inspected++;
                    if (!folderMap.TryGetValue(reference.FolderId.Value, out string? destinationFolder)) {
                        _skipped++;
                        AddDiagnostic(EmailDiagnostic.ForStore(
                            "EMAIL_STORE_MERGE_FOLDER_UNMAPPED",
                            "An item was skipped because its source folder was excluded or could not be mapped.",
                            OfficeDiagnosticSeverity.Warning));
                        ReportProgress(OfficeProgressStage.Rendering, sourceIndex);
                        continue;
                    }
                    PreparedItem prepared;
                    try {
                        prepared = PrepareWithRetry(session, reference, readOptions, deduplication != null,
                            verificationOptions);
                    } catch (Exception exception) when (CanSkipItem(exception)) {
                        _skipped++;
                        AddDiagnostic(EmailDiagnostic.ForStore(
                            "EMAIL_STORE_MERGE_ITEM_SKIPPED",
                            string.Concat("A source item could not be merged: ", exception.Message),
                            OfficeDiagnosticSeverity.Error));
                        if (!_options.ContinueOnError) throw;
                        ReportProgress(OfficeProgressStage.Rendering, sourceIndex);
                        continue;
                    }

                    // Destination mutations are intentionally outside the skippable source-read boundary.
                    // Any writer or dedup-index failure aborts the atomic merge instead of continuing from
                    // an uncertain intermediate state.
                    destinationWriteInProgress = true;
                    if (prepared.Digest != null && deduplication!.Contains(prepared.Digest)) {
                        destinationWriteInProgress = false;
                        _duplicates++;
                        ReportProgress(OfficeProgressStage.Rendering, sourceIndex);
                        continue;
                    }
                    EmailStoreItemId destinationItem = writer.AddItem(new EmailStoreFolderId(destinationFolder), prepared.Item.Document,
                        reference.IsAssociated, _cancellationToken);
                    mappings.Add(_written + 1, reference, destinationFolder, destinationItem.Value, prepared.ExpectedFingerprint);
                    if (prepared.Digest != null && !deduplication!.Add(prepared.Digest)) {
                        throw new InvalidDataException("The semantic deduplication index changed unexpectedly.");
                    }
                    destinationWriteInProgress = false;
                    _written++;
                    if (reference.IsOrphaned) {
                        AddDiagnostic(EmailDiagnostic.ForStore(
                            "EMAIL_STORE_MERGE_ORPHAN_RECOVERED",
                            "An item absent from its source contents table was recovered and merged.",
                            OfficeDiagnosticSeverity.Information));
                    }
                    ReportProgress(OfficeProgressStage.Rendering, sourceIndex);
                }
            } finally {
                // This compares the source again. By now its items and their deduplication digests are in the PST, so a source
                // that changed stops the merge and is never one to skip.
                sourceCheckInProgress = true;
                itemStream.Dispose();
                sourceCheckInProgress = false;
            }
            foreach (EmailDiagnostic diagnostic in session.Diagnostics) AddDiagnostic(diagnostic);
            completed = !truncated && !session.Diagnostics.Any(diagnostic => diagnostic.IndicatesIncompleteCatalog);
        } catch (Exception exception) when (!destinationWriteInProgress && !sourceCheckInProgress && CanSkipSource(exception)) {
            AddDiagnostic(EmailDiagnostic.ForStore(
                "EMAIL_STORE_MERGE_SOURCE_SKIPPED",
                string.Concat("A source could not be merged: ", exception.Message),
                OfficeDiagnosticSeverity.Error));
            if (!_options.ContinueOnSourceError) throw;
        } finally {
            _sourceReports.Add(new EmailStoreMergeSourceReport(source.Path, format, folderCount,
                _inspected - inspectedBefore, _written - writtenBefore,
                _duplicates - duplicateBefore, _skipped - skippedBefore,
                _retries - retriesBefore, completed, truncated));
        }
    }

    private EmailStore OpenWithRetry(EmailStoreMergeSource source) {
        int attempt = 0;
        while (true) {
            _cancellationToken.ThrowIfCancellationRequested();
            try {
                return EmailStore.Open(source.Path, source.ReaderOptions, _cancellationToken);
            } catch (IOException exception) when (exception is not OfficeLimitExceededException && attempt < _options.MaxRetries) {
                attempt++;
                _retries++;
                DelayRetry();
            }
        }
    }

    private PreparedItem PrepareWithRetry(EmailStore session,
        EmailStoreItemReference reference, EmailStoreItemReadOptions readOptions,
        bool createDigest, EmailSemanticComparisonOptions verificationOptions) {
        int attempt = 0;
        while (true) {
            _cancellationToken.ThrowIfCancellationRequested();
            try {
                EmailStoreItem item = session.ReadStreamedItem(reference, readOptions, _cancellationToken);
                byte[]? digest = createDigest
                    ? CreateDeduplicationDigest(item.Document, reference.IsAssociated)
                    : null;
                byte[] expectedFingerprint = EmailSemanticComparer.CreateFingerprint(
                    item.Document, verificationOptions, _cancellationToken).Digest;
                return new PreparedItem(item, digest, expectedFingerprint);
            } catch (IOException exception) when (exception is not OfficeLimitExceededException && attempt < _options.MaxRetries) {
                attempt++;
                _retries++;
                DelayRetry();
            }
        }
    }

    private Dictionary<string, string> CreateFolderMap(EmailStorePstWriter writer,
        EmailStore session, EmailStoreMergeSource source, int sourceIndex) {
        var map = new Dictionary<string, string>(StringComparer.Ordinal);
        if (_options.FolderMode == EmailStoreMergeFolderMode.Flatten) {
            foreach (EmailStoreFolderInfo folder in session.Folders) {
                if (!folder.IsSearchFolder || _options.IncludeSearchFolders) map[folder.Id.Value] = writer.RootFolderId.Value;
            }
            return map;
        }

        EmailStoreFolderId baseFolder = writer.RootFolderId;
        if (_options.FolderMode == EmailStoreMergeFolderMode.SeparateSourceRoots) {
            string label = CreateUniqueSourceRootName(source, session, sourceIndex);
            baseFolder = writer.AddFolder(label, writer.RootFolderId);
        }
        foreach (EmailStoreFolderInfo folder in session.Folders) {
            if (folder.ClassificationSource == EmailStoreFolderClassificationSource.SourceIdentifier &&
                (folder.SpecialFolderKind == EmailStoreSpecialFolderKind.Root ||
                 folder.SpecialFolderKind == EmailStoreSpecialFolderKind.IpmSubtree)) {
                map[folder.Id.Value] = baseFolder.Value;
            }
        }

        var pending = session.Folders.Where(folder => !map.ContainsKey(folder.Id.Value)).ToList();
        bool madeProgress;
        do {
            madeProgress = false;
            for (int index = pending.Count - 1; index >= 0; index--) {
                EmailStoreFolderInfo folder = pending[index];
                if (folder.IsSearchFolder && !_options.IncludeSearchFolders) {
                    pending.RemoveAt(index);
                    madeProgress = true;
                    continue;
                }
                string parent;
                if (folder.ParentId is not { } parentId) parent = baseFolder.Value;
                else if (!map.TryGetValue(parentId.Value, out parent!)) continue;
                map[folder.Id.Value] = MapFolder(writer, parent, folder);
                if (folder.IsSearchFolder) {
                    AddDiagnostic(EmailDiagnostic.ForStore(
                        "EMAIL_STORE_MERGE_SEARCH_FOLDER_STATIC",
                        "A source search folder was merged as a static folder.",
                        OfficeDiagnosticSeverity.Warning));
                }
                pending.RemoveAt(index);
                madeProgress = true;
            }
        } while (madeProgress && pending.Count > 0);

        foreach (EmailStoreFolderInfo folder in pending) {
            if (folder.IsSearchFolder && !_options.IncludeSearchFolders) continue;
            map[folder.Id.Value] = MapFolder(writer, baseFolder.Value, folder);
            AddDiagnostic(EmailDiagnostic.ForStore(
                "EMAIL_STORE_MERGE_FOLDER_PARENT_RECOVERED",
                "A folder with an unavailable or cyclic parent was attached to its source root.",
                OfficeDiagnosticSeverity.Warning));
        }
        return map;
    }

    private void CollectFolderRoleCandidates(EmailStore session, IReadOnlyDictionary<string, string> folderMap) {
        foreach (EmailStoreFolderInfo folder in session.Folders) {
            EmailStoreSpecialFolderKind role = folder.SpecialFolderKind;
            if (folder.ClassificationSource != EmailStoreFolderClassificationSource.SourceIdentifier ||
                role == EmailStoreSpecialFolderKind.Unknown || role == EmailStoreSpecialFolderKind.Root ||
                role == EmailStoreSpecialFolderKind.IpmSubtree) continue;
            // A new PST synthesizes these two mandatory containers. Report roles with source
            // content whose mapped folders do not take on the corresponding native role.
            if ((role == EmailStoreSpecialFolderKind.DeletedItems || role == EmailStoreSpecialFolderKind.SearchRoot) &&
                folder.ItemCount == 0 && !HasAssociatedItems(session, folder)) continue;
            string? candidate = null;
            if (_options.FolderMode != EmailStoreMergeFolderMode.Flatten && !folder.IsSearchFolder &&
                PstStoreWriterCore.CanAssignUserSpecialFolder(role)) {
                folderMap.TryGetValue(folder.Id.Value, out candidate);
            }
            if (_folderRoleCandidates.TryGetValue(role, out string? previous) &&
                !string.Equals(previous, candidate, StringComparison.Ordinal)) {
                candidate = null;
            }
            _folderRoleCandidates[role] = candidate;
        }
    }

    // Outlook leaves the number of associated items out of a folder that has none.
    private bool HasAssociatedItems(EmailStore session, EmailStoreFolderInfo folder) => folder.AssociatedItemCount is { } count
        ? count != 0
        : session.EnumerateItems(new EmailStoreEnumerationOptions {
            FolderId = folder.Id, IncludeRegularItems = false, IncludeAssociatedItems = true, MaxItems = 1
        }, _cancellationToken).Any();

    private IReadOnlyDictionary<EmailStoreSpecialFolderKind, string> ConfigureMergedFolderRoles(EmailStorePstWriter writer) {
        var destinationCounts = _folderRoleCandidates.Values.OfType<string>()
            .GroupBy(folder => folder, StringComparer.Ordinal)
            .ToDictionary(group => group.Key, group => group.Count(), StringComparer.Ordinal);
        var roles = new Dictionary<EmailStoreSpecialFolderKind, string>();
        foreach (KeyValuePair<EmailStoreSpecialFolderKind, string?> candidate in _folderRoleCandidates) {
            if (candidate.Value != null && destinationCounts[candidate.Value] == 1 &&
                writer.TryConfigureFolderRole(candidate.Value, candidate.Key)) {
                roles.Add(candidate.Key, candidate.Value);
            } else {
                AddDiagnostic(EmailDiagnostic.ForStore("EMAIL_STORE_PST_MERGE_FOLDER_ROLE_UNREPRESENTED",
                    "The merge did not preserve the source-native " + candidate.Key + " default-folder role.",
                    OfficeDiagnosticSeverity.Warning));
            }
        }
        return roles;
    }

    private string MapFolder(EmailStorePstWriter writer, string parent, EmailStoreFolderInfo folder) {
        if (_options.FolderMode != EmailStoreMergeFolderMode.MergeByFolderPath) {
            return writer.CopyFolder(folder.Name, parent, folder.ContainerClass);
        }
        string key = string.Concat(parent, "\0", folder.Name);
        if (_mergedFolders.TryGetValue(key, out DestinationFolder? existing)) {
            if (!string.Equals(existing.ContainerClass, folder.ContainerClass,
                StringComparison.OrdinalIgnoreCase)) {
                AddDiagnostic(EmailDiagnostic.ForStore(
                    "EMAIL_STORE_MERGE_FOLDER_CLASS_CONFLICT",
                    "Equivalent folder paths declared different container classes; the first declaration was retained.",
                    OfficeDiagnosticSeverity.Warning));
            }
            return existing.Id;
        }
        string id = writer.CopyFolder(folder.Name, parent, folder.ContainerClass);
        _mergedFolders.Add(key, new DestinationFolder(id, folder.ContainerClass));
        return id;
    }

    private string CreateUniqueSourceRootName(EmailStoreMergeSource source,
        EmailStore session, int sourceIndex) {
        string label = source.DisplayName ?? session.DisplayName ?? SourceFileName(source.Path);
        if (string.IsNullOrWhiteSpace(label)) {
            label = string.Concat("Source ", (sourceIndex + 1).ToString(CultureInfo.InvariantCulture));
        }
        string candidate = label.Trim();
        int suffix = 2;
        while (!_sourceRootNames.Add(candidate)) {
            candidate = string.Concat(label.Trim(), " [", suffix.ToString(CultureInfo.InvariantCulture), "]");
            suffix++;
        }
        return candidate;
    }

    private byte[] CreateDeduplicationDigest(EmailDocument document, bool associated) {
        byte[] semantic = EmailSemanticComparer.CreateFingerprint(
            document, _deduplicationOptions, _cancellationToken).Digest;
        using (SHA256 sha = SHA256.Create()) {
            var domain = new byte[semantic.Length + 1];
            domain[0] = associated ? (byte)1 : (byte)0;
            Buffer.BlockCopy(semantic, 0, domain, 1, semantic.Length);
            return sha.ComputeHash(domain);
        }
    }

    private void DelayRetry() {
        if (_options.RetryDelay == TimeSpan.Zero) return;
        Task.Delay(_options.RetryDelay, _cancellationToken).GetAwaiter().GetResult();
    }

    // The number of items isn't known before every source is read, so the name says which source is being read.
    private void ReportProgress(OfficeProgressStage stage, int sourceIndex) =>
        _options.Progress?.Report(new OfficeProgress(stage, _inspected, stage == OfficeProgressStage.Completed ? _inspected : null,
            string.Concat("Source ", (sourceIndex + 1).ToString(CultureInfo.InvariantCulture), " of ",
                _sources.Length.ToString(CultureInfo.InvariantCulture)), _destination));

    private void AddDiagnostic(EmailDiagnostic diagnostic) {
        if (_diagnostics.Count < _options.MaxDiagnostics) _diagnostics.Add(diagnostic);
        else _diagnosticsTruncated = true;
    }

    private bool CanSkipItem(Exception exception) =>
        _options.ContinueOnError && (exception is IOException || exception is InvalidDataException ||
            exception is NotSupportedException || exception is OfficeLimitExceededException { Owner: OfficeLimitOwners.EmailStore });

    private bool CanSkipSource(Exception exception) =>
        _options.ContinueOnSourceError && (exception is IOException || exception is InvalidDataException ||
            exception is NotSupportedException || exception is UnauthorizedAccessException ||
            exception is OfficeLimitExceededException { Owner: OfficeLimitOwners.EmailStore });

    private static string SourceFileName(string path) {
        string trimmed = path.TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
        string name = Path.GetFileNameWithoutExtension(trimmed);
        return string.IsNullOrWhiteSpace(name) ? Path.GetFileName(trimmed) : name;
    }

    /// <summary>Reads merged items again when only a value comparison can tell whether the PST holds them.</summary>
    private sealed class MergedSourceItems : IDisposable {
        private readonly EmailStorePstMerger _merger;
        private readonly EmailSemanticComparisonOptions _options;
        private EmailStore? _session;
        private int _sourceIndex = -1;

        internal MergedSourceItems(EmailStorePstMerger merger, EmailSemanticComparisonOptions options) {
            _merger = merger;
            _options = options;
        }

        /// <summary>Returns the item that was merged, or null when its source no longer provides it.</summary>
        internal EmailStoreItem? Read(PstConversionItemMap mapping, EmailStoreItemReadOptions readOptions,
            CancellationToken cancellationToken) {
            int index = _merger._sources.Length - 1;
            while (_merger._firstOrdinals[index] == 0 || _merger._firstOrdinals[index] > mapping.Ordinal) index--;
            try {
                if (index != _sourceIndex) {
                    Close();
                    _sourceIndex = index;
                    _session = _merger.OpenWithRetry(_merger._sources[index]);
                    // Never closed: each item is compared with the one that was merged, so the source is not checked again.
                    _session.BeginItemStream(cancellationToken);
                }
                if (_session == null) return null;
                EmailStoreItem item = _session.ReadStreamedItem(mapping.Source, readOptions, cancellationToken);
                byte[] fingerprint = EmailSemanticComparer.CreateFingerprint(item.Document, _options, cancellationToken).Digest;
                return fingerprint.SequenceEqual(mapping.SourceFingerprint!) ? item : null;
            } catch (Exception exception) when (exception is IOException or InvalidDataException or
                NotSupportedException or KeyNotFoundException or UnauthorizedAccessException) {
                return null;
            }
        }

        private void Close() {
            _session?.Dispose();
            _session = null;
        }

        public void Dispose() => Close();
    }

    private sealed class DestinationFolder {
        internal DestinationFolder(string id, string? containerClass) {
            Id = id;
            ContainerClass = containerClass;
        }
        internal string Id { get; }
        internal string? ContainerClass { get; }
    }

    private readonly struct PreparedItem {
        internal PreparedItem(EmailStoreItem item, byte[]? digest, byte[] expectedFingerprint) {
            Item = item;
            Digest = digest;
            ExpectedFingerprint = expectedFingerprint;
        }
        internal EmailStoreItem Item { get; }
        internal byte[]? Digest { get; }
        internal byte[] ExpectedFingerprint { get; }
    }
}
