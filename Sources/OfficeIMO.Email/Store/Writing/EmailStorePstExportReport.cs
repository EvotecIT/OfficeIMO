namespace OfficeIMO.Email.Store;

/// <summary>Outcome of converting a supported store into a new Unicode PST.</summary>
public sealed class EmailStorePstExportReport : OfficeConversionReport {
    private IReadOnlyList<OfficeDiagnostic> _fidelityDiagnostics;

    internal EmailStorePstExportReport(EmailStoreFormat sourceFormat,
        EmailStorePstWriteReport writeReport, int sourceFolders, int convertedItems,
        int skippedItems, EmailStorePstVerificationReport? verification,
        IReadOnlyList<EmailDiagnostic> diagnostics, EmailStoreSourceIdentity sourceIdentity,
        bool wasResumed, int? inspectedItems = null, bool wasTruncated = false) {
        SourceFormat = sourceFormat;
        WriteReport = writeReport;
        SourceFolders = sourceFolders;
        ConvertedItems = convertedItems;
        SkippedItems = skippedItems;
        Verification = verification;
        SourceIdentity = sourceIdentity;
        WasResumed = wasResumed;
        InspectedItems = inspectedItems ?? checked(convertedItems + skippedItems);
        WasTruncated = wasTruncated;
        var additional = new List<EmailDiagnostic>();
        if (skippedItems > 0) {
            additional.Add(EmailStoreFidelityProjection.Create(
                "EMAIL_STORE_ITEMS_SKIPPED",
                skippedItems + " source item(s) were skipped during conversion.",
                OfficeConversionLossKind.Omission,
                "source-items"));
        }
        if (verification?.IsSuccessful == false) {
            additional.Add(EmailStoreFidelityProjection.Create(
                "EMAIL_STORE_PST_VERIFICATION_FAILED",
                "Post-write PST verification did not preserve the selected source semantics.",
                OfficeConversionLossKind.Failure,
                "verification"));
        }
        NativeDiagnostics = EmailStoreFidelityProjection.Append(
            EmailStoreFidelityProjection.AppendMissing(diagnostics, writeReport.NativeDiagnostics), additional.ToArray());
        _fidelityDiagnostics = EmailStoreFidelityProjection.Project(NativeDiagnostics);
    }

    /// <summary>Detected source format.</summary>
    public EmailStoreFormat SourceFormat { get; }
    /// <summary>Final PST creation report.</summary>
    public EmailStorePstWriteReport WriteReport { get; }
    /// <summary>Size of the source in bytes. Compare it with <see cref="EmailStorePstWriteReport.BytesWritten"/> on <see cref="WriteReport"/> to see what a compaction saved.</summary>
    public long SourceBytes => SourceIdentity.Length;
    /// <summary>Number of source folders considered.</summary>
    public int SourceFolders { get; }
    /// <summary>Number of source item references processed across the complete migration, including resume.</summary>
    public int InspectedItems { get; }
    /// <summary>Whether the item budget stopped the migration before the selected enumeration ended.</summary>
    public bool WasTruncated { get; }
    /// <summary>Number of items written.</summary>
    public int ConvertedItems { get; }
    /// <summary>Number of items skipped after a reported read or fidelity failure. Search-folder copies that were not selected are inspected but not counted here.</summary>
    public int SkippedItems { get; }
    /// <summary>Post-write semantic verification, or null when verification was disabled.</summary>
    public EmailStorePstVerificationReport? Verification { get; }
    /// <summary>Every finding of the conversion, the PST writer and the verification, and the summary of what was left out.</summary>
    public IReadOnlyList<EmailDiagnostic> NativeDiagnostics { get; private set; }
    /// <summary>Privacy-safe exact source identity checked before and after migration.</summary>
    public EmailStoreSourceIdentity SourceIdentity { get; }
    /// <summary>True when this run continued an integrity-checked migration checkpoint.</summary>
    public bool WasResumed { get; }
    /// <summary>Category-preserving Store conversion diagnostics.</summary>
    protected override IReadOnlyList<global::OfficeIMO.OfficeDiagnostic> GetDiagnostics() => FidelityDiagnostics;
    private IReadOnlyList<global::OfficeIMO.OfficeDiagnostic> FidelityDiagnostics => _fidelityDiagnostics;
    /// <summary>True when conversion approximated, omitted, or failed to preserve source content.</summary>
    public override bool HasLoss => _fidelityDiagnostics.Any(static diagnostic =>
        diagnostic.LossKind != OfficeConversionLossKind.None);

    /// <summary>The same outcome with one more finding.</summary>
    internal EmailStorePstExportReport With(EmailDiagnostic diagnostic) {
        var copy = (EmailStorePstExportReport)MemberwiseClone();
        copy.NativeDiagnostics = EmailStoreFidelityProjection.Append(NativeDiagnostics, diagnostic);
        copy._fidelityDiagnostics = EmailStoreFidelityProjection.Project(copy.NativeDiagnostics);
        return copy;
    }
}
