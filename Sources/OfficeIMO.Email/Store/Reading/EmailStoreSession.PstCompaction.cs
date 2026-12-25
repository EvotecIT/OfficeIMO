namespace OfficeIMO.Email.Store;

public sealed partial class EmailStoreSession {
    /// <summary>
    /// Scans lightweight summaries and produces a no-write capacity/selection plan for a distinct compacted PST.
    /// </summary>
    public EmailStorePstCompactionPlan PlanPstCompaction(string destinationPath,
        EmailStorePstCompactionOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(destinationPath);
        ThrowIfDisposed();
        EmailStorePstCompactionOptions effective = (options ??
            new EmailStorePstCompactionOptions()).Validated();
        string destination = Path.GetFullPath(destinationPath);
        var diagnostics = new List<EmailStoreDiagnostic>();
        if (Format != EmailStoreFormat.Pst) {
            diagnostics.Add(new EmailStoreDiagnostic(
                "EMAIL_STORE_PST_COMPACT_SOURCE_FORMAT",
                "Verified PST compaction requires a PST source. Use SaveAsPst for other store formats.",
                OfficeDiagnosticSeverity.Error,
                destination));
        }
        if (IsPstPasswordProtected) {
            diagnostics.Add(new EmailStoreDiagnostic(
                "EMAIL_STORE_PST_COMPACT_PASSWORD_UNSUPPORTED",
                "The managed writer cannot preserve legacy PST password protection, so compaction is blocked.",
                OfficeDiagnosticSeverity.Error,
                destination));
        }
        try {
            ThrowIfStoreSourceDestination(destination, "PST compaction");
        } catch (InvalidOperationException exception) {
            diagnostics.Add(new EmailStoreDiagnostic(
                "EMAIL_STORE_PST_COMPACT_DESTINATION_SOURCE",
                exception.Message,
                OfficeDiagnosticSeverity.Error,
                destination));
        }
        if (File.Exists(destination) && !effective.OverwriteExisting) {
            diagnostics.Add(new EmailStoreDiagnostic(
                "EMAIL_STORE_PST_COMPACT_DESTINATION_EXISTS",
                "The compacted destination already exists and FileConflict is Fail.",
                OfficeDiagnosticSeverity.Error,
                destination));
        }

        int probeLimit = effective.MaxItems == int.MaxValue ? int.MaxValue : effective.MaxItems + 1;
        var enumeration = new EmailStoreEnumerationOptions {
            IncludeAssociatedItems = effective.IncludeAssociatedItems,
            IncludeOrphanedItems = effective.IncludeOrphanedItems,
            MaxItems = probeLimit
        };
        int scanned = 0;
        int selected = 0;
        int associated = 0;
        int orphaned = 0;
        int excludedSearch = 0;
        int unknown = 0;
        long estimate = effective.FixedPstOverheadBytes;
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
                ? effective.UnknownItemEstimateBytes
                : summary.DeclaredSize!.Value;
            estimate = checked(estimate + payload + effective.PerItemOverheadBytes);
            if (unknownSize) unknown++;
            if (reference.IsAssociated) associated++;
            if (reference.IsOrphaned) orphaned++;
            selected++;
        }
        if (limit) diagnostics.Add(new EmailStoreDiagnostic(
            "EMAIL_STORE_PST_COMPACT_ITEM_LIMIT",
            string.Concat("At least one item was omitted after MaxItems=",
                effective.MaxItems.ToString(CultureInfo.InvariantCulture), "."),
            OfficeDiagnosticSeverity.Error,
            destination));
        if (excludedSearch > 0) diagnostics.Add(new EmailStoreDiagnostic(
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
    public EmailStorePstCompactionReport CompactToPst(string destinationPath,
        EmailStorePstCompactionOptions? options = null,
        CancellationToken cancellationToken = default) {
        EmailStorePstCompactionPlan plan = PlanPstCompaction(
            destinationPath, options, cancellationToken);
        if (!plan.IsExecutable) throw new InvalidOperationException(
            "The PST compaction plan has blocking diagnostics and cannot be executed.");
        EmailStorePstCompactionOptions effective = plan.Options;
        var conversionOptions = new EmailStorePstConversionOptions {
            FileConflict = effective.OverwriteExisting ? OfficeFileConflictPolicy.Replace : OfficeFileConflictPolicy.Fail,
            LossPolicy = effective.LossPolicy,
            ContinueOnError = effective.ContinueOnItemError,
            IncludeAssociatedItems = effective.IncludeAssociatedItems,
            IncludeOrphanedItems = effective.IncludeOrphanedItems,
            IncludeSearchFolders = effective.IncludeSearchFolders,
            MaxItems = effective.MaxItems,
            MaxNestedMessageDepth = effective.MaxNestedMessageDepth,
            DisplayName = effective.DisplayName,
            VerificationOptions = effective.VerificationOptions,
            MaxVerificationIssues = effective.MaxVerificationIssues
        };
        EmailStorePstConversionReport conversion = SaveAsPst(
            plan.DestinationPath, conversionOptions, cancellationToken);
        return new EmailStorePstCompactionReport(plan, conversion);
    }
}
