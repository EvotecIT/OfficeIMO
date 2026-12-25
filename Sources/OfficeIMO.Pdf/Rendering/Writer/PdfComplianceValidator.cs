namespace OfficeIMO.Pdf;

internal static class PdfComplianceValidator {
    // All declared A/UA claims participate in the gate, including combined output.
    private static IEnumerable<PdfComplianceProfile> RequestedProfiles(PdfCreateOptions options) {
        if (options.ComplianceProfile == PdfComplianceProfile.None) yield break;
        var profiles = new HashSet<PdfComplianceProfile> { options.ComplianceProfile };
        if (options.PdfAIdentification is PdfAIdentification a)
            profiles.Add(PdfComplianceProfileFacts.FindPdfA(a.Part, a.Conformance)!.Value);
        if (options.PdfUaIdentification is PdfUaIdentification ua)
            profiles.Add(ua.Part == 2 ? PdfComplianceProfile.PdfUa2 : PdfComplianceProfile.PdfUa1);
        if (options.ElectronicInvoiceMetadata != null) profiles.Add(PdfComplianceProfile.FacturX);
        foreach (PdfComplianceProfile profile in profiles) yield return profile;
    }

    internal static void ValidateGeneratedDocument(PdfCreateOptions options, string? documentTitle, PdfGeneratedDocumentComplianceEvidence evidence) {
        Guard.NotNull(options, nameof(options));
        Guard.NotNull(evidence, nameof(evidence));
        foreach (PdfComplianceProfile profile in RequestedProfiles(options)) {
            ThrowForGaps(profile, PdfComplianceAnalyzer.AssessDocument(profile, options, evidence, documentTitle), "generation");
        }
    }

    internal static bool RequiresExactArtifactValidation(PdfCreateOptions options) => options.ComplianceProfile != PdfComplianceProfile.None;

    /// <summary>Prevents native save options from retaining identification that prohibits encryption.</summary>
    internal static void ValidateOutputEncryptionIdentification(PdfReadDocument document) {
        PdfXmpMetadataInfo? xmp = document.XmpMetadata;
        PdfDocumentProperties metadata = document.Metadata;
        if (xmp?.HasPdfAIdentification == true || xmp?.HasPdfXIdentification == true ||
            xmp?.HasElectronicInvoiceMetadata == true || !string.IsNullOrEmpty(metadata.PdfXVersion) ||
            !string.IsNullOrEmpty(metadata.PdfXConformance))
            throw new ArgumentException("PDF Standard encryption cannot retain PDF/A, PDF/X, Factur-X, or ZUGFeRD identification.");
    }

    internal static void ValidateGeneratedArtifact(
        PdfCreateOptions options, byte[] artifact,
        PdfLoadOptions? readOptions = null, System.Threading.CancellationToken cancellationToken = default) {
        Guard.NotNull(options, nameof(options));
        Guard.NotNull(artifact, nameof(artifact));
        cancellationToken.ThrowIfCancellationRequested();
        foreach (PdfComplianceProfile profile in RequestedProfiles(options)) {
            ThrowForGaps(profile, PdfComplianceAnalyzer.AssessReadback(profile, artifact, cancellationToken, readOptions), "exact-artifact");
        }
    }

    private static void ThrowForGaps(PdfComplianceProfile profile, PdfComplianceReadinessReport readiness, string stage) {
        PdfComplianceRequirement[] gaps = readiness.Requirements.Where(requirement =>
            !PdfComplianceProofReport.IsExternalValidationRequirement(requirement.Id) &&
            requirement.Status != PdfComplianceRequirementStatus.Satisfied).ToArray();
        if (gaps.Length == 0) return;
        throw new InvalidOperationException(profile.DisplayName() + " " + stage + " requirements are not satisfied: " +
            string.Join("; ", gaps.Select(static requirement => requirement.Id + ": " + requirement.Diagnostic)));
    }
}
