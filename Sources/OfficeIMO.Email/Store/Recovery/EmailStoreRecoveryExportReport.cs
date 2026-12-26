namespace OfficeIMO.Email.Store;

/// <summary>Corruption-tolerant export result for indexed items absent from normal folder tables.</summary>
public sealed class EmailStoreRecoveryExportReport : OfficeConversionReport {
    private readonly IReadOnlyList<OfficeDiagnostic> _fidelityDiagnostics;

    internal EmailStoreRecoveryExportReport(string destinationDirectory,
        EmailStoreRecoveryReport discovery, string? manifestPath,
        IReadOnlyList<EmailStoreExportEntry> entries,
        IReadOnlyList<EmailDiagnostic> diagnostics) {
        DestinationDirectory = destinationDirectory;
        Discovery = discovery;
        ManifestPath = manifestPath;
        Entries = entries;
        int failedCount = entries.Count(static entry => !entry.Succeeded);
        NativeDiagnostics = EmailStoreFidelityProjection.CollectExport(
            diagnostics,
            entries.Select(static entry => entry.Diagnostics),
            discovery.StoppedAtLimit,
            "EMAIL_STORE_RECOVERY_DISCOVERY_TRUNCATED",
            "The configured recovery bound stopped discovery before every candidate item was examined.",
            failedCount,
            "EMAIL_STORE_RECOVERY_ITEMS_OMITTED",
            failedCount + " discovered recoverable item(s) did not produce a destination artifact.",
            destinationDirectory);
        _fidelityDiagnostics = EmailStoreFidelityProjection.Project(NativeDiagnostics);
    }

    /// <summary>Absolute recovery-export root.</summary>
    public string DestinationDirectory { get; }
    /// <summary>Bounded non-mutating recovery discovery that supplied the item references.</summary>
    public EmailStoreRecoveryReport Discovery { get; }
    /// <summary>Committed recovery manifest path, or null when disabled or unsuccessful.</summary>
    public string? ManifestPath { get; }
    /// <summary>Per-recovered-item export outcomes.</summary>
    public IReadOnlyList<EmailStoreExportEntry> Entries { get; }
    /// <summary>Every finding: of discovery, the source, the manifest and each item, and the summary of what was left out.</summary>
    public IReadOnlyList<EmailDiagnostic> NativeDiagnostics { get; }
    /// <summary>Successfully preserved recovered items.</summary>
    public int SucceededCount => Entries.Count(entry => entry.Succeeded);
    /// <summary>Recovered references that could not be read or serialized.</summary>
    public int FailedCount => Entries.Count - SucceededCount;
    /// <summary>Whether discovery covered its selected scope and every discovered item was preserved.</summary>
    public bool IsComplete => !Discovery.StoppedAtLimit && FailedCount == 0;
    /// <summary>Whether discovery, export, or manifest processing produced an error.</summary>
    public bool HasErrors => FailedCount > 0 || NativeDiagnostics.Any(diagnostic =>
        diagnostic.Severity == OfficeDiagnosticSeverity.Error);

    /// <summary>Category-preserving discovery, item, truncation, and publication diagnostics.</summary>
    protected override IReadOnlyList<global::OfficeIMO.OfficeDiagnostic> GetDiagnostics() => FidelityDiagnostics;
    private IReadOnlyList<global::OfficeIMO.OfficeDiagnostic> FidelityDiagnostics => _fidelityDiagnostics;

    /// <summary>Whether recovery approximated, omitted, or failed to preserve discovered source content.</summary>
    public override bool HasLoss => _fidelityDiagnostics.Any(static diagnostic =>
        diagnostic.LossKind != OfficeConversionLossKind.None);

}
