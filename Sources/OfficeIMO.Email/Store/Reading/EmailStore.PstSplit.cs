using OfficeIMO.Core.Internal;
using OfficeIMO.Email;

namespace OfficeIMO.Email.Store;

public sealed partial class EmailStore {
    /// <summary>
    /// Builds a read-only query/size partition plan. No item payloads are read and no files are written.
    /// </summary>
    public EmailStorePstSplitPlan PlanPstSplit(string outputBasePath,
        EmailStorePstSplitOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(outputBasePath);
        ThrowIfDisposed();
        EmailStorePstSplitOptions effective = EmailStorePstSplitOptions.Snapshot(options);
        string outputBase = Path.GetFullPath(outputBasePath);
        EmailStoreQuery query = effective.Query ?? new EmailStoreQuery {
            Scope = { IncludeAssociatedItems = true, IncludeOrphanedItems = true },
            Sort = { new EmailStoreSort(EmailStoreFields.ReceivedAt), new EmailStoreSort(EmailStoreFields.SentAt) }
        };
        IReadOnlyList<EmailStoreSearchResult> matches = SelectAll(query, out int itemsScanned, out bool scanLimitReached,
            cancellationToken);
        var diagnostics = new List<EmailDiagnostic>();
        if (scanLimitReached) {
            diagnostics.Add(EmailDiagnostic.ForStore(
                "EMAIL_STORE_PST_SPLIT_QUERY_LIMIT",
                "The query scan bound was reached; execution is blocked because the selected set is incomplete.",
                OfficeDiagnosticSeverity.Error,
                outputBase));
        }

        HashSet<string> excludedSearchFolderIds = effective.IncludeSearchFolders
            ? new HashSet<string>(StringComparer.Ordinal)
            : new HashSet<string>(Folders.Where(folder => folder.IsSearchFolder)
                .Select(folder => folder.Id.Value), StringComparer.Ordinal);
        EmailStoreSearchResult[] eligibleRows = matches.Where(row =>
            !excludedSearchFolderIds.Contains(row.Reference.FolderId.Value)).ToArray();
        int excludedSearchItems = matches.Count - eligibleRows.Length;
        if (excludedSearchItems > 0) {
            diagnostics.Add(EmailDiagnostic.ForStore(
                "EMAIL_STORE_PST_SPLIT_SEARCH_ITEMS_EXCLUDED",
                string.Concat(excludedSearchItems.ToString(CultureInfo.InvariantCulture),
                    " search-folder item(s) are intentionally excluded by the split policy."),
                OfficeDiagnosticSeverity.Information,
                outputBase));
        }

        var parts = new List<EmailStorePstSplitPlanPart>();
        var current = new List<EmailStoreItemReference>();
        long currentBytes = 0;
        bool currentOversized = false;
        int unknownSizeItems = 0;
        foreach (EmailStoreSearchResult row in eligibleRows) {
            cancellationToken.ThrowIfCancellationRequested();
            long itemBytes = EstimateSplitItemBytes(row.Summary, out bool unknown);
            if (unknown) unknownSizeItems++;
            if (current.Count > 0 && currentBytes > effective.MaxEstimatedBytesPerPart -
                Math.Min(itemBytes, effective.MaxEstimatedBytesPerPart)) {
                if (!CompletePlannedPart(parts, current, currentBytes, currentOversized,
                    outputBase, effective, diagnostics)) break;
                current = new List<EmailStoreItemReference>();
                currentBytes = 0;
                currentOversized = false;
            }
            if (parts.Count >= effective.MaxParts) break;
            current.Add(row.Reference);
            currentBytes = checked(currentBytes + itemBytes);
            if (itemBytes > effective.MaxEstimatedBytesPerPart) currentOversized = true;
        }
        if (current.Count > 0 && parts.Count < effective.MaxParts) {
            CompletePlannedPart(parts, current, currentBytes, currentOversized,
                outputBase, effective, diagnostics);
        }
        int selected = parts.Sum(part => part.Items.Count);
        if (selected < eligibleRows.Length) {
            diagnostics.Add(EmailDiagnostic.ForStore(
                "EMAIL_STORE_PST_SPLIT_PART_LIMIT",
                string.Concat(eligibleRows.Length - selected,
                    " selected item(s) were omitted after MaxParts=",
                    effective.MaxParts.ToString(CultureInfo.InvariantCulture), "."),
                OfficeDiagnosticSeverity.Error,
                outputBase));
        }
        foreach (EmailStorePstSplitPlanPart part in parts) {
            ThrowIfStoreSourceDestination(part.DestinationPath, "PST split");
            if (File.Exists(part.DestinationPath) && effective.FileConflict == OfficeFileConflictPolicy.Fail) {
                diagnostics.Add(EmailDiagnostic.ForStore(
                    "EMAIL_STORE_PST_SPLIT_DESTINATION_EXISTS",
                    "A planned part already exists and FileConflict is Fail.",
                    OfficeDiagnosticSeverity.Error,
                    part.DestinationPath));
            }
        }
        return new EmailStorePstSplitPlan(this, outputBase, effective,
            itemsScanned, eligibleRows.Length, scanLimitReached, unknownSizeItems,
            parts.AsReadOnly(), diagnostics.AsReadOnly());
    }

    /// <summary>
    /// Executes a dry-run plan by staging every part, reopening and semantically verifying every written item,
    /// then committing the complete output set with rollback protection for replaced destinations.
    /// </summary>
    public EmailStorePstSplitReport ExecutePstSplit(EmailStorePstSplitPlan plan,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(plan);
        ThrowIfDisposed();
        plan.ValidateOwner(this);
        if (!plan.IsExecutable) throw new InvalidOperationException(
            "The PST split plan is incomplete or has blocking diagnostics and cannot be executed.");
        foreach (EmailStorePstSplitPlanPart part in plan.Parts) {
            cancellationToken.ThrowIfCancellationRequested();
            ThrowIfStoreSourceDestination(part.DestinationPath, "PST split");
            OfficeFileCommit.EnsureTargetDirectory(part.DestinationPath);
            if (File.Exists(part.DestinationPath) && plan.Options.FileConflict == OfficeFileConflictPolicy.Fail) {
                throw new IOException(string.Concat("The planned split destination now exists: ",
                    part.DestinationPath));
            }
        }

        var staged = new List<StagedSplitPart>(plan.Parts.Count);
        try {
            var state = new SplitProgress(plan.Options, plan.SelectedItems);
            using (BeginItemStream(cancellationToken)) {
                foreach (EmailStorePstSplitPlanPart part in plan.Parts) {
                    cancellationToken.ThrowIfCancellationRequested();
                    staged.Add(WriteAndVerifySplitPart(part, plan.Options, state, cancellationToken));
                }
            }
            // What the source could not list or read is missing from every part.
            var sourceDiagnostics = new List<EmailDiagnostic>();
            IncludeMigrationSourceDiagnostics(sourceDiagnostics);
            if (plan.Options.LossPolicy == OfficeLossPolicy.Fail && sourceDiagnostics.Any(EmailStoreFidelityProjection.HasLoss)) {
                throw new InvalidOperationException(EmailStoreFidelityProjection.BlockedMessage("PST split", sourceDiagnostics));
            }
            state.Report(OfficeProgressStage.Saving, plan.OutputBasePath);
            CommitSplitSet(staged, plan.Options.FileConflict == OfficeFileConflictPolicy.Replace, cancellationToken);
            var reports = staged.Select(item => item.ToCommittedReport()).ToArray();
            state.Report(OfficeProgressStage.Completed, plan.OutputBasePath);
            return new EmailStorePstSplitReport(plan, reports,
                plan.Diagnostics.Concat(sourceDiagnostics).Concat(reports.SelectMany(report => report.NativeDiagnostics)).ToArray());
        } finally {
            foreach (StagedSplitPart part in staged) {
                OfficeFileCommit.DeleteIfExists(part.StagingPath);
                OfficeFileCommit.DeleteIfExists(part.BackupPath);
            }
        }
    }

    /// <summary>Plans and executes a verified split in one call.</summary>
    public EmailStorePstSplitReport SplitToPst(string outputBasePath,
        EmailStorePstSplitOptions? options = null,
        CancellationToken cancellationToken = default) =>
        ExecutePstSplit(PlanPstSplit(outputBasePath, options, cancellationToken), cancellationToken);

    private StagedSplitPart WriteAndVerifySplitPart(EmailStorePstSplitPlanPart part,
        EmailStorePstSplitOptions options, SplitProgress state, CancellationToken cancellationToken) {
        string stagingPath = OfficeFileCommit.CreateStagingPath(part.DestinationPath);
        var diagnostics = new List<EmailDiagnostic>();
        int skipped = 0;
        var conversionOptions = new EmailStorePstExportOptions {
            FileConflict = OfficeFileConflictPolicy.Fail,
            LossPolicy = options.LossPolicy,
            ContinueOnError = options.ContinueOnError,
            Scope = { IncludeAssociatedItems = true, IncludeOrphanedItems = true },
            IncludeSearchFolders = options.IncludeSearchFolders,
            MaxItems = Math.Max(1, part.Items.Count),
            MaxNestedMessageDepth = options.MaxNestedMessageDepth,
            DisplayName = string.Concat(DisplayName ?? "OfficeIMO", " - Part ",
                part.Number.ToString(CultureInfo.InvariantCulture)),
            VerificationOptions = options.VerificationOptions,
            MaxVerificationIssues = options.MaxVerificationIssues
        };
        var writerOptions = new EmailStorePstWriterOptions {
            DisplayName = conversionOptions.DisplayName,
            FileConflict = conversionOptions.FileConflict,
            LossPolicy = conversionOptions.LossPolicy,
            MaxFolders = Math.Max(1, Folders.Count + 8),
            MaxItems = conversionOptions.MaxItems,
            MaxNestedMessageDepth = options.MaxNestedMessageDepth,
            MaxOutputBytes = state.RemainingBytes
        };
        try {
            EmailStorePstWriteReport writeReport;
            EmailStorePstVerificationReport verification;
            using (EmailStorePstWriter writer = EmailStorePstWriter.Create(stagingPath, writerOptions))
            using (var mappings = new PstConversionMappingJournal(stagingPath)) {
                Dictionary<string, string> folderMap = CreatePstFolderMap(
                    writer, conversionOptions, diagnostics);
                var readOptions = new EmailStoreItemReadOptions {
                    Parts = EmailStoreItemReadParts.All,
                    PreferStreamingAttachmentContent = true
                };
                int written = 0;
                foreach (EmailStoreItemReference reference in part.Items) {
                    cancellationToken.ThrowIfCancellationRequested();
                    EmailStoreFolderInfo? sourceFolder = Folders.FirstOrDefault(folder =>
                        folder.Id == reference.FolderId);
                    if (sourceFolder?.IsSearchFolder == true && !options.IncludeSearchFolders) {
                        skipped++;
                        diagnostics.Add(EmailDiagnostic.ForStore(
                            "EMAIL_STORE_PST_SPLIT_SEARCH_FOLDER_SKIPPED",
                            "A selected search-folder item was skipped because IncludeSearchFolders is false.",
                            OfficeDiagnosticSeverity.Warning,
                            reference.Id.Value));
                        continue;
                    }
                    if (!folderMap.TryGetValue(reference.FolderId.Value, out string? destinationFolder)) {
                        skipped++;
                        diagnostics.Add(EmailDiagnostic.ForStore(
                            "EMAIL_STORE_PST_SPLIT_FOLDER_UNMAPPED",
                            "A selected item's folder was not mapped into the output part.",
                            OfficeDiagnosticSeverity.Error,
                            reference.Id.Value));
                        if (!options.ContinueOnError) throw new InvalidDataException(
                            "A selected item folder could not be mapped.");
                        continue;
                    }
                    EmailStoreItem? item = null;
                    try {
                        item = ReadStreamedItem(reference, readOptions, cancellationToken);
                    } catch (Exception exception) when (options.ContinueOnError &&
                        (exception is InvalidDataException || exception is NotSupportedException ||
                         exception is IOException || exception is OfficeLimitExceededException { Owner: OfficeLimitOwners.EmailStore })) {
                        skipped++;
                        diagnostics.Add(EmailDiagnostic.ForStore(
                            "EMAIL_STORE_PST_SPLIT_ITEM_SKIPPED",
                            string.Concat("A selected item could not be read: ", exception.Message),
                            OfficeDiagnosticSeverity.Error,
                            reference.Id.Value));
                    }
                    if (item != null) {
                        EmailStoreItemId destinationItemId = writer.AddItem(new EmailStoreFolderId(destinationFolder),
                            item.Document, reference.IsAssociated, cancellationToken);
                        int mappingOrdinal = checked(written + 1);
                        mappings.Add(mappingOrdinal, reference, destinationFolder, destinationItemId.Value);
                        written = mappingOrdinal;
                        state.ItemWritten(part.DestinationPath);
                    }
                }
                if (written == 0) throw new InvalidDataException(
                    "A planned split part did not contain any writable selected items.");
                writeReport = writer.Complete(cancellationToken);
                state.PartWritten(writeReport.BytesWritten);
                diagnostics.AddRange(writeReport.WriterDiagnostics);
                verification = VerifyPstConversion(writeReport, mappings,
                    conversionOptions, diagnostics, manifestStagingPath: null, cancellationToken);
            }
            if (!verification.IsSuccessful) throw new InvalidDataException(
                "A staged PST split part failed semantic verification and was not committed.");
            if (options.LossPolicy == OfficeLossPolicy.Fail && diagnostics.Any(diagnostic =>
                diagnostic.Severity != OfficeDiagnosticSeverity.Information)) {
                throw new InvalidDataException(
                    "A staged PST split part emitted a fidelity diagnostic and was not committed.");
            }
            return new StagedSplitPart(part, stagingPath, writeReport, verification,
                skipped, diagnostics.AsReadOnly());
        } catch {
            OfficeFileCommit.DeleteIfExists(stagingPath);
            throw;
        }
    }

    private static void CommitSplitSet(IReadOnlyList<StagedSplitPart> staged,
        bool overwriteExisting, CancellationToken cancellationToken) {
        using var publication = new PstPublicationLocks(staged.Select(static part => part.Plan.DestinationPath), cancellationToken);
        foreach (StagedSplitPart part in staged) {
            part.DestinationExisted = File.Exists(part.Plan.DestinationPath);
            if (part.DestinationExisted) {
                if (!overwriteExisting) throw new IOException(string.Concat(
                    "A split destination was created before commit: ", part.Plan.DestinationPath));
                part.BackupPath = OfficeFileCommit.CreateStagingPath(part.Plan.DestinationPath);
                File.Copy(part.Plan.DestinationPath, part.BackupPath, overwrite: false);
            }
        }

        var committed = new List<StagedSplitPart>();
        try {
            foreach (StagedSplitPart part in staged) {
                OfficeFileCommit.CommitTemporaryFile(part.StagingPath, part.Plan.DestinationPath,
                    part.DestinationExisted
                        ? OfficeFileCommit.ConflictPolicy.Replace
                        : OfficeFileCommit.ConflictPolicy.FailIfExists);
                part.StagingPath = string.Empty;
                committed.Add(part);
            }
        } catch (Exception commitException) {
            var rollbackFailures = new List<Exception>();
            for (int index = committed.Count - 1; index >= 0; index--) {
                StagedSplitPart part = committed[index];
                try {
                    if (part.DestinationExisted && part.BackupPath != null) {
                        OfficeFileCommit.CommitTemporaryFileAtomically(part.BackupPath,
                            part.Plan.DestinationPath, OfficeFileCommit.ConflictPolicy.Replace);
                        part.BackupPath = null;
                    } else {
                        File.Delete(part.Plan.DestinationPath);
                    }
                } catch (Exception rollbackException) {
                    string? retainedBackup = part.BackupPath;
                    // Give the caller ownership of the recovery file. The outer cleanup only owns
                    // staging files and backups that can still be discarded safely.
                    part.BackupPath = null;
                    string message = $"Could not roll back split destination '{part.Plan.DestinationPath}'.";
                    if (retainedBackup != null) message += $" The backup was staged at '{retainedBackup}'.";
                    rollbackFailures.Add(new IOException(message, rollbackException));
                }
            }
            if (rollbackFailures.Count > 0) {
                rollbackFailures.Insert(0, commitException);
                throw new AggregateException(
                    "The PST split commit failed and at least one destination rollback also failed.",
                    rollbackFailures);
            }
            throw;
        }
        foreach (StagedSplitPart part in staged) {
            OfficeFileCommit.DeleteIfExists(part.BackupPath);
            part.BackupPath = null;
        }
    }

    private static long EstimateSplitItemBytes(EmailStoreItemSummary summary, out bool unknown) {
        unknown = !summary.DeclaredSize.HasValue || summary.DeclaredSize.Value <= 0;
        long payload = unknown ? UnknownItemEstimateBytes : summary.DeclaredSize!.Value;
        return checked(payload + PerItemOverheadBytes);
    }

    private static bool CompletePlannedPart(ICollection<EmailStorePstSplitPlanPart> parts,
        IReadOnlyList<EmailStoreItemReference> items, long estimatedBytes, bool oversized,
        string outputBase, EmailStorePstSplitOptions options,
        ICollection<EmailDiagnostic> diagnostics) {
        if (parts.Count >= options.MaxParts) return false;
        int number = parts.Count + 1;
        string destination = BuildSplitPartPath(outputBase, number);
        parts.Add(new EmailStorePstSplitPlanPart(number, destination, items.ToArray(),
            estimatedBytes, options.MaxEstimatedBytesPerPart, oversized));
        if (oversized) {
            diagnostics.Add(EmailDiagnostic.ForStore(
                "EMAIL_STORE_PST_SPLIT_OVERSIZED_ITEM",
                "One selected item alone exceeds the configured estimated part target; it remains isolated in its own part.",
                OfficeDiagnosticSeverity.Information,
                destination));
        }
        return true;
    }

    private static string BuildSplitPartPath(string outputBase, int number) {
        string directory = Path.GetDirectoryName(outputBase) ?? Path.GetFullPath(".");
        string extension = Path.GetExtension(outputBase);
        string stem = string.Equals(extension, ".pst", StringComparison.OrdinalIgnoreCase)
            ? Path.GetFileNameWithoutExtension(outputBase)
            : Path.GetFileName(outputBase);
        return Path.Combine(directory, string.Concat(stem, ".part",
            number.ToString("D3", CultureInfo.InvariantCulture), ".pst"));
    }

    /// <summary>Items and bytes written across all parts of one split.</summary>
    private sealed class SplitProgress {
        private readonly EmailStorePstSplitOptions _options;
        private readonly int _total;
        private int _items;
        private long _bytes;

        internal SplitProgress(EmailStorePstSplitOptions options, int total) {
            _options = options;
            _total = total;
        }

        /// <summary>What MaxOutputBytes leaves for the next part. At least 1, so the writer reports the limit itself.</summary>
        internal long RemainingBytes => _options.MaxOutputBytes == long.MaxValue ? long.MaxValue : Math.Max(1, _options.MaxOutputBytes - _bytes);

        internal void ItemWritten(string destination) {
            _items++;
            Report(OfficeProgressStage.Rendering, destination);
        }

        internal void PartWritten(long bytes) => _bytes += bytes;

        internal void Report(OfficeProgressStage stage, string destination) =>
            _options.Progress?.Report(new OfficeProgress(stage, _items, _total, destinationPath: destination, completedBytes: _bytes));
    }

    private sealed class StagedSplitPart {
        internal StagedSplitPart(EmailStorePstSplitPlanPart plan, string stagingPath,
            EmailStorePstWriteReport writeReport, EmailStorePstVerificationReport verification,
            int skippedItems, IReadOnlyList<EmailDiagnostic> diagnostics) {
            Plan = plan;
            StagingPath = stagingPath;
            WriteReport = writeReport;
            Verification = verification;
            SkippedItems = skippedItems;
            Diagnostics = diagnostics;
        }
        internal EmailStorePstSplitPlanPart Plan { get; }
        internal string StagingPath { get; set; }
        internal string? BackupPath { get; set; }
        internal bool DestinationExisted { get; set; }
        internal EmailStorePstWriteReport WriteReport { get; }
        internal EmailStorePstVerificationReport Verification { get; }
        internal int SkippedItems { get; }
        internal IReadOnlyList<EmailDiagnostic> Diagnostics { get; }
        internal EmailStorePstSplitPartReport ToCommittedReport() {
            EmailStorePstWriteReport report = WriteReport.WithDestination(Plan.DestinationPath, new FileInfo(Plan.DestinationPath).Length);
            return new EmailStorePstSplitPartReport(Plan, report, Verification,
                SkippedItems, Diagnostics);
        }
    }
}
