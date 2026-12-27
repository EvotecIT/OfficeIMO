namespace OfficeIMO.Pdf;

/// <summary>
/// Immutable exact-PDF snapshot and matching internal readiness evidence for external compliance validation.
/// </summary>
public sealed class PdfComplianceArtifact {
    private readonly byte[] _bytes;
    private readonly PdfLoadOptions? _readOptions;

    internal PdfComplianceArtifact(
        byte[] bytes,
        PdfComplianceReadinessReport readiness,
        PdfLoadOptions? readOptions) {
        Guard.NotNull(bytes, nameof(bytes));
        Guard.NotNull(readiness, nameof(readiness));

        _bytes = bytes;
        _readOptions = readOptions;
        Readiness = readiness;
        ArtifactSha256 = PdfArtifactFingerprint.ComputeSha256(bytes);
    }

    /// <summary>Requested compliance profile captured with this exact artifact.</summary>
    public PdfComplianceProfile Profile => Readiness.Profile;

    /// <summary>Internal generation/readback readiness captured for this exact artifact.</summary>
    public PdfComplianceReadinessReport Readiness { get; }

    /// <summary>Lowercase SHA-256 of the exact artifact bytes.</summary>
    public string ArtifactSha256 { get; }

    /// <summary>Exact artifact size in bytes.</summary>
    public long ArtifactSizeBytes => _bytes.LongLength;

    /// <summary>Returns a caller-owned copy of the exact bytes to save or pass to external validators.</summary>
    public byte[] ToBytes() => (byte[])_bytes.Clone();

    /// <summary>
    /// Combines the captured readiness with external validator results bound to this exact artifact.
    /// </summary>
    public PdfComplianceProofReport AssessProof(
        IEnumerable<PdfExternalValidationResult>? externalValidations = null) =>
        PdfComplianceAnalyzer.AssessProof(Readiness, _bytes, externalValidations, _readOptions);

    /// <summary>
    /// Validates these exact bytes with an installed veraPDF and returns a result for <see cref="AssessProof"/>.
    /// A PDF that breaks the profile returns <see cref="PdfExternalValidationStatus.Failed"/> with the failed rules in
    /// <see cref="PdfExternalValidationResult.Diagnostic"/>. A missing veraPDF, a timeout, or a report that is missing, incomplete or
    /// for another profile returns <see cref="PdfExternalValidationStatus.Error"/> with the reason.
    /// </summary>
    /// <param name="veraPdfPath">Path of the installed veraPDF command, for example <c>verapdf</c> or <c>verapdf.bat</c> in its folder. It is started directly, and never downloaded.</param>
    /// <param name="timeout">Time after which veraPDF and the processes it started are stopped; two minutes when null.</param>
    /// <param name="cancellationToken">Stops veraPDF and throws <see cref="OperationCanceledException"/>.</param>
    /// <exception cref="NotSupportedException">veraPDF has no rules for <see cref="Profile"/>; it covers PDF/A, PDF/UA and the PDF/A-3 container of invoices.</exception>
    public Task<PdfExternalValidationResult> ValidateWithVeraPdfAsync(string veraPdfPath, TimeSpan? timeout = null, CancellationToken cancellationToken = default) {
        Guard.NotNullOrWhiteSpace(veraPdfPath, nameof(veraPdfPath));
        TimeSpan limit = timeout ?? PdfVeraPdfValidator.DefaultTimeout;
        if (limit <= TimeSpan.Zero || limit.TotalMilliseconds > int.MaxValue) throw new ArgumentOutOfRangeException(nameof(timeout));
        // An invoice is checked against the PDF/A-3 level it declares, the one its proof asks for.
        PdfComplianceProfile profile = Profile.IsElectronicInvoice()
            ? PdfComplianceAnalyzer.FindDeclaredPdfA(_bytes, _readOptions) is { } declared && declared.PdfATarget()!.Value.Part == 3 ? declared : PdfComplianceProfile.PdfA3B
            : Profile;
        if (PdfVeraPdfValidator.Flavour(profile) == null) throw new NotSupportedException("veraPDF does not check " + Readiness.DisplayName + ".");
        return PdfVeraPdfValidator.ValidateAsync(veraPdfPath, profile, _bytes, ArtifactSha256, limit, cancellationToken);
    }
}
