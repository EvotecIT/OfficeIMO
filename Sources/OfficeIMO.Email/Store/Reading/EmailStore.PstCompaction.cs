namespace OfficeIMO.Email.Store;

public sealed partial class EmailStore {
    // Planning estimates only: an item without a declared size, the rows and indexes one item adds, and an empty PST.
    private const long UnknownItemEstimateBytes = 1L * 1024 * 1024;
    private const long PerItemOverheadBytes = 16L * 1024;
    private const long FixedPstOverheadBytes = 1L * 1024 * 1024;

    /// <summary>
    /// Scans lightweight summaries and produces a no-write capacity/selection plan for a distinct compacted PST.
    /// </summary>
    public EmailStorePstCompactionPlan PlanPstCompaction(string destinationPath,
        EmailStorePstCompactionOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(destinationPath);
        ThrowIfDisposed();
        EmailStorePstCompactionOptions effective = EmailStorePstCompactionOptions.Snapshot(options);
        string destination = Path.GetFullPath(destinationPath);
        var diagnostics = new List<EmailDiagnostic>();
        if (Format != EmailStoreFormat.Pst) {
            diagnostics.Add(EmailDiagnostic.ForStore(
                "EMAIL_STORE_PST_COMPACT_SOURCE_FORMAT",
                "Verified PST compaction requires a PST source. Use SaveAsPst for other store formats.",
                OfficeDiagnosticSeverity.Error,
                destination));
        }
        if (IsPstPasswordProtected) {
            diagnostics.Add(EmailDiagnostic.ForStore(
                "EMAIL_STORE_PST_COMPACT_PASSWORD_UNSUPPORTED",
                "The managed writer cannot preserve legacy PST password protection, so compaction is blocked.",
                OfficeDiagnosticSeverity.Error,
                destination));
        }
        try {
            ThrowIfStoreSourceDestination(destination, "PST compaction");
        } catch (InvalidOperationException exception) {
            diagnostics.Add(EmailDiagnostic.ForStore(
                "EMAIL_STORE_PST_COMPACT_DESTINATION_SOURCE",
                exception.Message,
                OfficeDiagnosticSeverity.Error,
                destination));
        }
        if (File.Exists(destination) && effective.FileConflict == OfficeFileConflictPolicy.Fail) {
            diagnostics.Add(EmailDiagnostic.ForStore(
                "EMAIL_STORE_PST_COMPACT_DESTINATION_EXISTS",
                "The compacted destination already exists and FileConflict is Fail.",
                OfficeDiagnosticSeverity.Error,
                destination));
        }

        int probeLimit = effective.MaxItems == int.MaxValue ? int.MaxValue : effective.MaxItems + 1;
        var enumeration = effective.Scope.ToEnumeration(probeLimit);
        int scanned = 0;
        int selected = 0;
        int associated = 0;
        int orphaned = 0;
        int excludedSearch = 0;
        int unknown = 0;
        long estimate = FixedPstOverheadBytes;
        bool limit = false;
        using IDisposable? bulkRead = BeginBulkSummaryRead(cancellationToken);
        foreach (EmailStoreItemReference reference in EnumerateItems(enumeration, cancellationToken)) {
            cancellationToken.ThrowIfCancellationRequested();
            if (scanned >= effective.MaxItems) { limit = true; break; }
            scanned++;
            EmailStoreFolderInfo? folder = Folders.FirstOrDefault(item =>
                item.Id == reference.FolderId);
            if (folder?.IsSearchFolder == true && !effective.IncludeSearchFolders) {
                excludedSearch++;
                continue;
            }
            EmailStoreItemSummary summary = ReadSummary(reference, cancellationToken);
            bool unknownSize = !summary.DeclaredSize.HasValue || summary.DeclaredSize.Value <= 0;
            long payload = unknownSize
                ? UnknownItemEstimateBytes
                : summary.DeclaredSize!.Value;
            estimate = checked(estimate + payload + PerItemOverheadBytes);
            if (unknownSize) unknown++;
            if (reference.IsAssociated) associated++;
            if (reference.IsOrphaned) orphaned++;
            selected++;
        }
        if (limit) diagnostics.Add(EmailDiagnostic.ForStore(
            "EMAIL_STORE_PST_COMPACT_ITEM_LIMIT",
            string.Concat("At least one item was omitted after MaxItems=",
                effective.MaxItems.ToString(CultureInfo.InvariantCulture), "."),
            OfficeDiagnosticSeverity.Error,
            destination));
        if (excludedSearch > 0) diagnostics.Add(EmailDiagnostic.ForStore(
            "EMAIL_STORE_PST_COMPACT_SEARCH_ITEMS_EXCLUDED",
            string.Concat(excludedSearch.ToString(CultureInfo.InvariantCulture),
                " search-folder item(s) are intentionally excluded by the compaction policy."),
            effective.LossPolicy == OfficeLossPolicy.Fail
                ? OfficeDiagnosticSeverity.Error
                : OfficeDiagnosticSeverity.Warning,
            destination));
        diagnostics.AddRange(Diagnostics);
        return new EmailStorePstCompactionPlan(destination, effective, SourceLength,
            scanned, selected, associated, orphaned, excludedSearch, unknown,
            estimate, limit, diagnostics.AsReadOnly());
    }

    /// <summary>
    /// Rewrites the selected live PST data to a distinct destination, reopens it, compares every written item,
    /// and commits only after verification. This method never replaces the open source PST.
    /// </summary>
    public EmailStorePstExportReport CompactToPst(string destinationPath,
        EmailStorePstCompactionOptions? options = null,
        CancellationToken cancellationToken = default) {
        EmailStorePstCompactionPlan plan = PlanPstCompaction(
            destinationPath, options, cancellationToken);
        if (!plan.IsExecutable) throw new InvalidOperationException(
            "The PST compaction plan has blocking diagnostics and cannot be executed.");
        EmailStorePstCompactionOptions effective = plan.Options;
        var conversionOptions = new EmailStorePstExportOptions {
            FileConflict = effective.FileConflict,
            LossPolicy = effective.LossPolicy,
            ContinueOnError = effective.ContinueOnError,
            Progress = effective.Progress,
            MaxOutputBytes = effective.MaxOutputBytes,
            Scope = effective.Scope,
            IncludeSearchFolders = effective.IncludeSearchFolders,
            MaxItems = effective.MaxItems,
            MaxNestedMessageDepth = effective.MaxNestedMessageDepth,
            DisplayName = effective.DisplayName,
            VerificationOptions = effective.VerificationOptions,
            MaxVerificationIssues = effective.MaxVerificationIssues
        };
        EmailStorePstExportReport conversion = SaveAsPst(
            plan.DestinationPath, conversionOptions, cancellationToken);
        return conversion.Verification?.IsSuccessful == true && conversion.ConvertedItems == plan.SelectedItems && conversion.SkippedItems == 0
            ? conversion
            : conversion.With(EmailStoreFidelityProjection.Create(
                "EMAIL_STORE_PST_COMPACTION_VERIFICATION_FAILED",
                "The compacted PST did not contain and verify every selected item.",
                OfficeConversionLossKind.Failure,
                "verification"));
    }
}
