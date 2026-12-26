namespace OfficeIMO.Email.Store;

/// <summary>Outcome of merging multiple stores into a new Unicode PST.</summary>
public sealed class EmailStorePstMergeReport : OfficeConversionReport {
    internal const string DuplicatesOmitted = "EMAIL_STORE_MERGE_DUPLICATES_OMITTED";
    private readonly IReadOnlyList<OfficeDiagnostic> _fidelityDiagnostics;

    internal EmailStorePstMergeReport(EmailStorePstWriteReport writeReport,
        IReadOnlyList<EmailStoreMergeSourceReport> sources, int inspectedItems,
        int writtenItems, int duplicateItems, int skippedItems, int retryCount,
        IReadOnlyList<EmailDiagnostic> diagnostics, bool diagnosticsTruncated,
        EmailStorePstVerificationReport? verification = null) {
        WriteReport = writeReport;
        Sources = sources;
        InspectedItems = inspectedItems;
        WrittenItems = writtenItems;
        DuplicateItems = duplicateItems;
        SkippedItems = skippedItems;
        RetryCount = retryCount;
        DiagnosticsTruncated = diagnosticsTruncated;
        Verification = verification;
        var aggregate = new List<EmailDiagnostic>();
        if (duplicateItems > 0) {
            aggregate.Add(EmailStoreFidelityProjection.Create(
                DuplicatesOmitted,
                duplicateItems + " semantically duplicate source item(s) were omitted by the selected merge policy.",
                OfficeConversionLossKind.Omission,
                writeReport.DestinationPath));
        }
        if (skippedItems > 0) {
            aggregate.Add(EmailStoreFidelityProjection.Create(
                "EMAIL_STORE_MERGE_ITEMS_OMITTED",
                skippedItems + " source item(s) were skipped during merge.",
                OfficeConversionLossKind.Omission,
                writeReport.DestinationPath));
        }
        if (sources.Any(static source => !source.Completed)) {
            aggregate.Add(EmailStoreFidelityProjection.Create(
                "EMAIL_STORE_MERGE_SOURCE_INCOMPLETE",
                "At least one merge source was not enumerated to completion.",
                OfficeConversionLossKind.Failure,
                writeReport.DestinationPath));
        }
        if (verification?.IsSuccessful == false) {
            aggregate.Add(EmailStoreFidelityProjection.Create(
                "EMAIL_STORE_PST_MERGE_VERIFICATION_FAILED",
                "Post-write PST verification did not preserve the selected source semantics.",
                OfficeConversionLossKind.Failure,
                writeReport.DestinationPath));
        }
        if (diagnosticsTruncated) {
            aggregate.Add(EmailStoreFidelityProjection.Create(
                "EMAIL_STORE_MERGE_DIAGNOSTICS_TRUNCATED",
                "Additional merge diagnostics exceeded the configured retention bound.",
                OfficeConversionLossKind.Failure,
                writeReport.DestinationPath));
        }
        NativeDiagnostics = EmailStoreFidelityProjection.Append(
            EmailStoreFidelityProjection.AppendMissing(diagnostics, writeReport.NativeDiagnostics), aggregate.ToArray());
        _fidelityDiagnostics = EmailStoreFidelityProjection.Project(NativeDiagnostics);
        // The omission of duplicates that the merge policy asked for is a loss, but not an issue.
        HasIssues = diagnosticsTruncated || verification?.IsSuccessful == false ||
            diagnostics.Any(static diagnostic => diagnostic.Severity != OfficeDiagnosticSeverity.Information);
    }

    /// <summary>Committed destination PST report.</summary>
    public EmailStorePstWriteReport WriteReport { get; }
    /// <summary>Per-source aggregate reports.</summary>
    public IReadOnlyList<EmailStoreMergeSourceReport> Sources { get; }
    /// <summary>Whether the item budget stopped or prevented enumeration of any source.</summary>
    public bool WasTruncated => Sources.Any(source => source.WasTruncated);
    /// <summary>
    /// Semantic verification performed before publication. A published PST can contain readable items
    /// with semantic differences. In that case verification is unsuccessful and <see cref="HasLoss"/> is true.
    /// </summary>
    public EmailStorePstVerificationReport? Verification { get; }
    /// <summary>Total source items inspected.</summary>
    public int InspectedItems { get; }
    /// <summary>Total items written.</summary>
    public int WrittenItems { get; }
    /// <summary>Total semantic duplicates omitted.</summary>
    public int DuplicateItems { get; }
    /// <summary>Total items skipped after reported failures or mapping decisions.</summary>
    public int SkippedItems { get; }
    /// <summary>Total transient source I/O retries consumed.</summary>
    public int RetryCount { get; }
    /// <summary>Every retained finding of the merge and the PST writer, and the summary of what was left out.</summary>
    public IReadOnlyList<EmailDiagnostic> NativeDiagnostics { get; }
    /// <summary>Whether additional detailed diagnostics were omitted.</summary>
    public bool DiagnosticsTruncated { get; }
    /// <summary>Whether a source, the writer or the verification reported a warning or error.</summary>
    public bool HasIssues { get; }

    /// <summary>Category-preserving merge, omission, completion, and writer diagnostics.</summary>
    protected override IReadOnlyList<global::OfficeIMO.OfficeDiagnostic> GetDiagnostics() => FidelityDiagnostics;
    private IReadOnlyList<global::OfficeIMO.OfficeDiagnostic> FidelityDiagnostics => _fidelityDiagnostics;

    /// <summary>Whether merge approximated, omitted, or failed to preserve selected source content.</summary>
    public override bool HasLoss => _fidelityDiagnostics.Any(static diagnostic =>
        diagnostic.LossKind != OfficeConversionLossKind.None);

}
