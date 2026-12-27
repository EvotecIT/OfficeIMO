namespace OfficeIMO.Email.Store;

/// <summary>Per-item result of recovering a damaged DBX or OLM source into a directory.</summary>
public sealed class EmailStoreSalvageReport : OfficeConversionReport {
    private readonly IReadOnlyList<OfficeDiagnostic> _fidelityDiagnostics;

    internal EmailStoreSalvageReport(EmailStoreFormat sourceFormat, string destinationDirectory,
        string? manifestPath, bool stoppedAtLimit, IReadOnlyList<EmailStoreSalvageEntry> entries,
        IReadOnlyList<EmailDiagnostic> diagnostics, bool discoveryCompleted) {
        SourceFormat = sourceFormat;
        DestinationDirectory = destinationDirectory;
        ManifestPath = manifestPath;
        StoppedAtLimit = stoppedAtLimit;
        DiscoveryCompleted = discoveryCompleted;
        Entries = entries;
        OutputPath = destinationDirectory;
        ItemsWritten = entries.Count(static entry => entry.DestinationPath != null);
        var fidelity = new List<EmailDiagnostic>(diagnostics);
        foreach (EmailStoreSalvageEntry entry in entries) {
            // Item diagnostics carry conversion omissions that a recovered item can still have.
            fidelity.AddRange(entry.Diagnostics);
            if (entry.Status == EmailStoreSalvageStatus.Recovered) continue;
            fidelity.Add(EmailStoreFidelityProjection.Create(
                entry.Status == EmailStoreSalvageStatus.Partial
                    ? "EMAIL_STORE_SALVAGE_ITEM_PARTIAL"
                    : "EMAIL_STORE_SALVAGE_ITEM_NOT_RECOVERED",
                entry.Status == EmailStoreSalvageStatus.Partial
                    ? "Only part of the source item could be recovered."
                    : "The source item could not be recovered.",
                entry.Status == EmailStoreSalvageStatus.Partial
                    ? OfficeConversionLossKind.Approximation
                    : OfficeConversionLossKind.Failure,
                entry.ItemId.Value));
        }
        if (stoppedAtLimit) {
            fidelity.Add(EmailStoreFidelityProjection.Create("EMAIL_STORE_SALVAGE_TRUNCATED",
                "The configured item bound stopped recovery before every candidate item was examined.",
                OfficeConversionLossKind.Omission, destinationDirectory));
        }
        NativeDiagnostics = fidelity.AsReadOnly();
        _fidelityDiagnostics = EmailStoreFidelityProjection.Project(NativeDiagnostics);
        // An error in one part of an item that was still recovered makes the item partial, not the recovery failed.
        HasErrors = NotRecoveredCount > 0 || diagnostics.Any(static diagnostic => diagnostic.Severity == OfficeDiagnosticSeverity.Error);
    }

    /// <summary>Format of the damaged source.</summary>
    public EmailStoreFormat SourceFormat { get; }
    /// <summary>Absolute recovery root.</summary>
    public string DestinationDirectory { get; }
    /// <summary>Committed provenance manifest path, or null when disabled or unsuccessful.</summary>
    public string? ManifestPath { get; }
    /// <summary>Whether the item bound stopped recovery before every candidate was examined.</summary>
    public bool StoppedAtLimit { get; }
    /// <summary>
    /// Whether item discovery ran to the end of the recovered source. False when the recovered data could not be
    /// projected at all, so the absence of entries does not mean the source was empty.
    /// </summary>
    public bool DiscoveryCompleted { get; }
    /// <summary>Per-item outcomes in source order.</summary>
    public IReadOnlyList<EmailStoreSalvageEntry> Entries { get; }
    /// <summary>Every finding: of the source, the limits, publication and each item, and what was not recovered.</summary>
    public IReadOnlyList<EmailDiagnostic> NativeDiagnostics { get; }
    /// <summary>Items recovered completely.</summary>
    public int RecoveredCount => Entries.Count(static entry => entry.Status == EmailStoreSalvageStatus.Recovered);
    /// <summary>Items recovered with damaged, missing, or unverified parts.</summary>
    public int PartialCount => Entries.Count(static entry => entry.Status == EmailStoreSalvageStatus.Partial);
    /// <summary>Items found in the source that produced no artifact.</summary>
    public int NotRecoveredCount => Entries.Count(static entry => entry.Status == EmailStoreSalvageStatus.NotRecovered);
    /// <summary>Whether every candidate was examined and recovered completely.</summary>
    public bool IsComplete => DiscoveryCompleted && !StoppedAtLimit && Entries.All(static entry => entry.Status == EmailStoreSalvageStatus.Recovered);
    /// <summary>Whether any item failed or an error diagnostic was reported.</summary>
    public bool HasErrors { get; }

    /// <summary>Source damage, partial items, failed items, and truncation as fidelity diagnostics.</summary>
    protected override IReadOnlyList<global::OfficeIMO.OfficeDiagnostic> GetDiagnostics() => _fidelityDiagnostics;

    /// <summary>Whether recovery omitted, approximated, or failed to preserve source content.</summary>
    public override bool HasLoss => _fidelityDiagnostics.Any(static diagnostic =>
        diagnostic.LossKind != OfficeConversionLossKind.None);
}
