namespace OfficeIMO.Email.Store;

/// <summary>Result of exporting a store to separate messages, a mail directory or one mbox file, with one entry per message.</summary>
public sealed class EmailStoreExportReport : OfficeConversionReport {
    private readonly IReadOnlyList<OfficeDiagnostic> _fidelityDiagnostics;

    internal EmailStoreExportReport(string? destinationPath, bool wasTruncated,
        string? manifestPath, IReadOnlyList<EmailStoreExportEntry> entries,
        IReadOnlyList<EmailDiagnostic> diagnostics, bool isMbox = false) {
        DestinationPath = destinationPath;
        WasTruncated = wasTruncated;
        ManifestPath = manifestPath;
        Entries = entries;
        SessionDiagnostics = diagnostics;
        int failedCount = entries.Count(static entry => !entry.Succeeded);
        NativeDiagnostics = EmailStoreFidelityProjection.CollectExport(
            diagnostics,
            entries.Select(static entry => entry.Diagnostics),
            wasTruncated,
            isMbox ? "EMAIL_STORE_MBOX_SELECTION_TRUNCATED" : "EMAIL_STORE_EXPORT_SELECTION_TRUNCATED",
            isMbox ? "The configured item bound stopped mbox export before every selected source item was attempted."
                : "The configured item bound stopped export before every selected source item was attempted.",
            failedCount,
            isMbox ? "EMAIL_STORE_MBOX_ITEMS_OMITTED" : "EMAIL_STORE_EXPORT_ITEMS_OMITTED",
            failedCount + (isMbox ? " selected source item(s) were not appended to the mbox artifact."
                : " selected source item(s) did not produce a destination artifact."),
            destinationPath);
        _fidelityDiagnostics = EmailStoreFidelityProjection.Project(NativeDiagnostics);
    }

    /// <summary>Absolute path of the written directory or mbox file, or null when nothing was published.</summary>
    public string? DestinationPath { get; }

    /// <summary>Whether export stopped at the configured item bound.</summary>
    public bool WasTruncated { get; }

    /// <summary>Absolute manifest path when one was written.</summary>
    public string? ManifestPath { get; }

    /// <summary>Per-item export outcomes.</summary>
    public IReadOnlyList<EmailStoreExportEntry> Entries { get; }

    /// <summary>Every finding: of the session, the manifest and each message, and the summary of what was left out.</summary>
    public IReadOnlyList<EmailDiagnostic> NativeDiagnostics { get; }

    /// <summary>Only the findings that belong to no single message.</summary>
    internal IReadOnlyList<EmailDiagnostic> SessionDiagnostics { get; }

    /// <summary>Number of successfully written artifacts.</summary>
    public int SucceededCount => Entries.Count(item => item.Succeeded);

    /// <summary>Number of items that did not produce a valid artifact.</summary>
    public int FailedCount => Entries.Count - SucceededCount;

    /// <summary>Total serialized artifact bytes.</summary>
    public long BytesWritten => Entries.Sum(item => item.BytesWritten);

    /// <summary>Whether any session, manifest, or item error was reported.</summary>
    public bool HasErrors => DestinationPath == null || NativeDiagnostics.Any(item => item.Severity == OfficeDiagnosticSeverity.Error) ||
        Entries.Any(item => !item.Succeeded);

    /// <summary>Category-preserving session, item, truncation, and publication diagnostics.</summary>
    protected override IReadOnlyList<global::OfficeIMO.OfficeDiagnostic> GetDiagnostics() => FidelityDiagnostics;
    private IReadOnlyList<global::OfficeIMO.OfficeDiagnostic> FidelityDiagnostics => _fidelityDiagnostics;

    /// <summary>Whether the export approximated, omitted, or failed to preserve selected source content.</summary>
    public override bool HasLoss => _fidelityDiagnostics.Any(static diagnostic =>
        diagnostic.LossKind != OfficeConversionLossKind.None);

}
