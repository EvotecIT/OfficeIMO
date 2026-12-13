using OfficeIMO.Provenance;

namespace OfficeIMO.Workflows;

/// <summary>The published JSON document for one provenance result, as written by <see cref="OfficeProvenanceReportSerializer"/>. Enum values are carried by name.</summary>
/// <param name="Schema">Schema identifier and version.</param>
/// <param name="InputPath">Inspected file name or path.</param>
/// <param name="InputSha256">SHA-256 of the input in lowercase hexadecimal.</param>
/// <param name="OutputSha256">SHA-256 of the written copy, when one was written.</param>
/// <param name="CoverageNotes">What the checks cover for this format.</param>
/// <param name="Checks">Which checks ran.</param>
/// <param name="RequestId">Caller-provided request identifier.</param>
/// <param name="Operation">Requested operation.</param>
/// <param name="Status">Final status.</param>
/// <param name="FailureKind">Failure classification.</param>
/// <param name="OwnerPackage">Package that handles the format.</param>
/// <param name="OutputPath">Written copy, when one was written.</param>
/// <param name="InputBytes">Input size.</param>
/// <param name="OutputBytes">Output size.</param>
/// <param name="DurationMilliseconds">Elapsed time.</param>
/// <param name="Summary">Readable summary.</param>
/// <param name="Inspection">Structural inspection, for an inspection.</param>
/// <param name="Assessment">Structural, text, verification and provider results, for an assessment.</param>
/// <param name="Before">Inspection of the input, for a removal.</param>
/// <param name="After">Inspection of the written copy, for a removal.</param>
/// <param name="Changes">Removed carriers.</param>
/// <param name="WasChanged">Whether the output differs from the input.</param>
/// <param name="WasReserialized">Whether the document was written again rather than patched.</param>
/// <param name="WereInvalidatedSignaturesRemoved">Whether signatures the change invalidated were removed.</param>
/// <param name="Diagnostics">Workflow findings.</param>
public sealed record OfficeProvenanceReportDocument(
    string Schema,
    string? InputPath, string? InputSha256, string? OutputSha256, string CoverageNotes, OfficeProvenanceReportDocument.CheckStates Checks,
    string RequestId,
    string Operation,
    string Status,
    string FailureKind,
    string OwnerPackage,
    string? OutputPath,
    long InputBytes,
    long OutputBytes,
    double DurationMilliseconds,
    string Summary,
    OfficeProvenanceReportDocument.InspectionReport? Inspection,
    OfficeProvenanceReportDocument.AssessmentSummary? Assessment,
    OfficeProvenanceReportDocument.InspectionReport? Before,
    OfficeProvenanceReportDocument.InspectionReport? After,
    IReadOnlyList<OfficeProvenanceReportDocument.Change> Changes,
    bool WasChanged,
    bool WasReserialized,
    bool WereInvalidatedSignaturesRemoved,
    IReadOnlyList<OfficeProvenanceReportDocument.DiagnosticEntry> Diagnostics) {

    /// <summary>State of each check: whether it ran, was skipped or is unavailable.</summary>
    /// <param name="Structural">Carrier inspection.</param>
    /// <param name="TextIntegrity">Hidden-character inspection.</param>
    /// <param name="Verification">Signature verification.</param>
    /// <param name="ProviderSignals">Provider detectors.</param>
    public sealed record CheckStates(string Structural, string TextIntegrity, string Verification, string ProviderSignals);

    /// <summary>Provenance carriers found in one file.</summary>
    /// <param name="Format">Detected file format.</param>
    /// <param name="Evidence">Carriers found.</param>
    /// <param name="Diagnostics">Inspection messages.</param>
    /// <param name="HasC2paManifest">Whether an embedded C2PA manifest is present.</param>
    /// <param name="HasExternalC2paManifest">Whether the file points to a C2PA manifest elsewhere.</param>
    /// <param name="HasGenerativeAiDeclaration">Whether a carrier declares generative AI.</param>
    public sealed record InspectionReport(string Format, IReadOnlyList<EvidenceItem> Evidence, IReadOnlyList<string> Diagnostics,
        bool HasC2paManifest, bool HasExternalC2paManifest, bool HasGenerativeAiDeclaration);

    /// <summary>One provenance carrier.</summary>
    /// <param name="Carrier">Carrier kind.</param>
    /// <param name="Location">Where it is in the file.</param>
    /// <param name="IsStructurallyValid">Whether its structure is well formed.</param>
    /// <param name="PayloadLength">Payload size in bytes.</param>
    /// <param name="Value">Declared value, when it is text.</param>
    /// <param name="DigitalSourceKind">Declared digital source.</param>
    public sealed record EvidenceItem(string Carrier, string Location, bool IsStructurallyValid, long PayloadLength, string? Value, string DigitalSourceKind) {
        /// <summary>Summary of the C2PA manifest, when the carrier holds one.</summary>
        public Manifest? Manifest { get; init; }
    }

    /// <summary>What a C2PA manifest states. Its statements, certificate names included, are unverified; <see cref="Checks"/> and the verification result say what was verified.</summary>
    /// <param name="Label">Manifest label.</param>
    /// <param name="ClaimGenerator">Software that wrote the claim.</param>
    /// <param name="Title">Declared title.</param>
    /// <param name="Format">Declared media type.</param>
    /// <param name="Actions">Declared actions.</param>
    /// <param name="Ingredients">Declared source material.</param>
    /// <param name="SignedBy">Name in the signing certificate.</param>
    /// <param name="CertificateIssuer">Issuer of the signing certificate.</param>
    /// <param name="ManifestCount">Manifests in the store.</param>
    /// <param name="DeclaresGenerativeAi">Whether the manifest declares generative AI.</param>
    public sealed record Manifest(string? Label, string? ClaimGenerator, string? Title, string? Format,
        IReadOnlyList<ManifestAction> Actions, IReadOnlyList<string> Ingredients, string? SignedBy,
        string? CertificateIssuer, int ManifestCount, bool DeclaresGenerativeAi);

    /// <summary>One action a manifest declares.</summary>
    /// <param name="Action">Action identifier, such as c2pa.edited.</param>
    /// <param name="SoftwareAgent">Software that performed it.</param>
    /// <param name="DigitalSourceType">Declared digital source type URI.</param>
    /// <param name="DigitalSourceKind">Recognized digital source.</param>
    /// <param name="When">Declared time.</param>
    public sealed record ManifestAction(string Action, string? SoftwareAgent, string? DigitalSourceType, string DigitalSourceKind, string? When);

    /// <summary>Results of every assessment check.</summary>
    /// <param name="Structural">Carrier inspection.</param>
    /// <param name="TextIntegrityStatus">State of the hidden-character check.</param>
    /// <param name="VerificationStatus">State of signature verification.</param>
    /// <param name="ProviderSignalsStatus">State of the provider detectors.</param>
    /// <param name="Verification">Verification result, when it ran.</param>
    /// <param name="TextIntegrity">Hidden characters, when the check ran.</param>
    /// <param name="ProviderSignals">Provider results.</param>
    public sealed record AssessmentSummary(InspectionReport Structural, string TextIntegrityStatus, string VerificationStatus, string ProviderSignalsStatus,
        VerificationSummary? Verification, IReadOnlyList<TextFinding>? TextIntegrity, IReadOnlyList<Signal> ProviderSignals);

    /// <summary>Result of signature verification.</summary>
    /// <param name="ProviderName">Verifier.</param>
    /// <param name="Status">Verification status.</param>
    /// <param name="Findings">Verifier messages.</param>
    /// <param name="RawReport">The verifier's own report, when it returned one.</param>
    public sealed record VerificationSummary(string ProviderName, string Status, IReadOnlyList<string> Findings, string? RawReport);

    /// <summary>One suspicious character.</summary>
    /// <param name="Kind">Kind of character.</param>
    /// <param name="Risk">Assessed risk.</param>
    /// <param name="TextOffset">Offset in the text at the location.</param>
    /// <param name="TextLength">Length in UTF-16 code units.</param>
    /// <param name="CodePoint">Unicode code point.</param>
    /// <param name="UnicodeNotation">Code point as U+XXXX.</param>
    /// <param name="Location">Where the text is in the file.</param>
    public sealed record TextFinding(string Kind, string Risk, int TextOffset, int TextLength, int CodePoint, string UnicodeNotation, string Location);

    /// <summary>Result of one provider detector.</summary>
    /// <param name="ProviderName">Detector.</param>
    /// <param name="SignalKind">Kind of signal.</param>
    /// <param name="Status">Detection status.</param>
    /// <param name="Findings">Detector messages.</param>
    public sealed record Signal(string ProviderName, string SignalKind, string Status, IReadOnlyList<string> Findings) {
        /// <summary>The detector's score and threshold, when it reported them.</summary>
        public OfficeProvenanceSignalMeasurement? Measurement { get; init; }
    }

    /// <summary>One removed carrier.</summary>
    /// <param name="Carrier">Carrier kind.</param>
    /// <param name="Location">Where it was in the file.</param>
    /// <param name="RemovedBytes">Removed payload size.</param>
    public sealed record Change(string Carrier, string Location, long RemovedBytes);

    /// <summary>One workflow finding.</summary>
    /// <param name="Code">Stable code.</param>
    /// <param name="Message">Readable message.</param>
    /// <param name="Severity">Severity name.</param>
    /// <param name="Stage">Workflow stage.</param>
    /// <param name="Details">Additional values by name.</param>
    public sealed record DiagnosticEntry(string Code, string Message, string Severity, string? Stage, IReadOnlyDictionary<string, string> Details);
}
