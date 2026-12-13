using OfficeIMO.Internal;
using System.Text.Json;
using System.Text.Json.Serialization;
using System.Security.Cryptography;
using OfficeIMO.Provenance;

namespace OfficeIMO.Workflows;

/// <summary>Canonical versioned provenance report transport for local and memory-only hosts.</summary>
public static class OfficeProvenanceReportSerializer {
    /// <summary>Serializes one immutable workflow result with string enums and explicit check states.</summary>
    public static string Serialize(OfficeProvenanceWorkflowResult result) =>
        JsonSerializer.Serialize(Create(result), ProvenanceReportJsonContext.Default.OfficeProvenanceReportDocument);

    /// <summary>Serializes a batch using the same item contract as single reports.</summary>
    public static string SerializeBatch(IReadOnlyList<OfficeProvenanceWorkflowResult> results) =>
        JsonSerializer.Serialize(new ProvenanceReportBatch("officeimo.provenance.batch.v2", results.Select(Create).ToArray()),
            ProvenanceReportJsonContext.Default.ProvenanceReportBatch);

    /// <summary>Creates a workflow result for already inspected memory-only bytes without reading a path.</summary>
    public static OfficeProvenanceWorkflowResult FromBuffer(string fileName, byte[] input, OfficeProvenanceReport inspection,
        OfficeProvenanceRemovalResult? removal = null) {
        ArgumentNullException.ThrowIfNull(input);
        ArgumentNullException.ThrowIfNull(inspection);
        return new OfficeProvenanceWorkflowResult(Guid.NewGuid().ToString("N"),
            removal == null ? OfficeProvenanceWorkflowOperation.Inspect : OfficeProvenanceWorkflowOperation.Remove,
            OfficeWorkflowStatus.Completed, OfficeWorkflowFailureKind.None,
            OfficeProvenanceWorkflowCatalog.FindByPath(fileName)?.OwnerPackage ?? "OfficeIMO.Core", null,
            input.LongLength, removal?.DataLength ?? 0, TimeSpan.Zero,
            removal == null ? "Structural inspection completed." : "Selected provenance carriers were processed in a separate copy.",
            Array.Empty<OfficeDiagnostic>(), inspection: removal == null ? inspection : null,
            before: removal?.Before, after: removal?.After, changes: removal?.Changes,
            wasReserialized: removal?.WasReserialized ?? false,
            wereInvalidatedSignaturesRemoved: removal?.WereInvalidatedSignaturesRemoved ?? false,
            inputPath: fileName, inputSha256: OfficeRuntimeCompatibility.ToHexString(OfficeRuntimeCompatibility.HashSha256(input)).ToLowerInvariant(),
            outputSha256: removal == null ? null : OfficeRuntimeCompatibility.ToHexString(removal.ComputeDataSha256()).ToLowerInvariant());
    }

    /// <summary>Creates a transport document retaining evidence, diagnostic detail and check coverage.</summary>
    public static OfficeProvenanceReportDocument Create(OfficeProvenanceWorkflowResult result) => new(
        "officeimo.provenance.result.v2",
        result.InputPath, result.InputSha256, result.OutputSha256,
        OfficeProvenanceWorkflowCatalog.FindByPath(result.InputPath ?? "")?.Notes ?? "",
        new OfficeProvenanceReportDocument.CheckStates(result.Checks.Structural.ToString(),
            result.Checks.TextIntegrity.ToString(), result.Checks.Verification.ToString(), result.Checks.ProviderSignals.ToString()),
        result.RequestId,
        result.Operation.ToString(),
        result.Status.ToString(),
        result.FailureKind.ToString(),
        result.OwnerPackage,
        result.OutputPath,
        result.InputBytes,
        result.OutputBytes,
        result.Duration.TotalMilliseconds,
        result.Summary,
        result.Inspection is null ? null : Describe(result.Inspection),
        result.Assessment is null ? null : Describe(result.Assessment),
        result.Before is null ? null : Describe(result.Before),
        result.After is null ? null : Describe(result.After),
        result.Changes.Select(change => new OfficeProvenanceReportDocument.Change(
            change.Carrier.ToString(), change.Location, change.RemovedBytes)).ToArray(),
        result.WasChanged,
        result.WasReserialized,
        result.WereInvalidatedSignaturesRemoved,
        result.Diagnostics.Select(diagnostic => new OfficeProvenanceReportDocument.DiagnosticEntry(
            diagnostic.Code,
            diagnostic.Message,
            diagnostic.Severity.ToString(),
            diagnostic.Details.TryGetValue(WorkflowDiagnostics.Stage, out string? stage) ? stage : null,
            DetailsOf(diagnostic))).ToArray());

    // The published document has its own stage field and keeps an engine's source, location and loss among the details.
    private static Dictionary<string, string> DetailsOf(OfficeDiagnostic diagnostic) {
        Dictionary<string, string> details = diagnostic.Details.Where(detail => detail.Key != WorkflowDiagnostics.Stage).ToDictionary(detail => detail.Key, detail => detail.Value, StringComparer.Ordinal);
        if (diagnostic.Format != null) {
            details["source"] = diagnostic.Format;
            details["lossKind"] = diagnostic.LossKind.ToString();
        }
        if (diagnostic.Location != null) details["location"] = diagnostic.Location;
        return details;
    }

    private static OfficeProvenanceReportDocument.AssessmentSummary Describe(OfficeProvenanceAssessmentReport report) => new(
        Describe(report.Structural),
        report.TextIntegrityStatus.ToString(), report.VerificationStatus.ToString(), report.ProviderSignalsStatus.ToString(),
        report.Verification is null ? null : new OfficeProvenanceReportDocument.VerificationSummary(
            report.Verification.ProviderName,
            report.Verification.Status.ToString(),
            report.Verification.Findings,
            report.Verification.RawReport),
        report.TextIntegrity?.Findings.Select(finding => new OfficeProvenanceReportDocument.TextFinding(
            finding.Kind.ToString(),
            finding.Risk.ToString(),
            finding.TextOffset,
            finding.TextLength,
            finding.CodePoint,
            finding.UnicodeNotation,
            finding.Location)).ToArray(),
        report.ProviderSignals.Select(signal => new OfficeProvenanceReportDocument.Signal(
            signal.ProviderName,
            signal.SignalKind.ToString(),
            signal.Status.ToString(),
            signal.Findings) { Measurement = signal.Measurement }).ToArray());

    private static OfficeProvenanceReportDocument.InspectionReport Describe(OfficeProvenanceReport report) => new(
        report.Format.ToString(),
        report.Evidence.Select(evidence => new OfficeProvenanceReportDocument.EvidenceItem(
            evidence.Carrier.ToString(),
            evidence.Location,
            evidence.IsStructurallyValid,
            evidence.PayloadLength,
            evidence.Value,
            evidence.DigitalSourceKind.ToString()) {
                Manifest = evidence.Manifest is null ? null : Describe(evidence.Manifest)
            }).ToArray(),
        report.Diagnostics,
        report.HasC2paManifest,
        report.HasExternalC2paManifest,
        report.HasGenerativeAiDeclaration);

    private static OfficeProvenanceReportDocument.Manifest Describe(OfficeC2paManifestSummary manifest) => new(
        manifest.Label, manifest.ClaimGenerator, manifest.Title, manifest.Format,
        manifest.Actions.Select(action => new OfficeProvenanceReportDocument.ManifestAction(action.Action, action.SoftwareAgent,
            action.DigitalSourceType, action.DigitalSourceKind.ToString(), action.When)).ToArray(),
        manifest.Ingredients, manifest.SignedBy, manifest.CertificateIssuer, manifest.ManifestCount,
        manifest.DeclaresGenerativeAi);
}

internal sealed record ProvenanceReportBatch(string Schema, IReadOnlyList<OfficeProvenanceReportDocument> Results);

[JsonSourceGenerationOptions(PropertyNamingPolicy = JsonKnownNamingPolicy.CamelCase,
    DefaultIgnoreCondition = JsonIgnoreCondition.WhenWritingNull, GenerationMode = JsonSourceGenerationMode.Metadata)]
[JsonSerializable(typeof(OfficeProvenanceReportDocument))]
[JsonSerializable(typeof(ProvenanceReportBatch))]
internal sealed partial class ProvenanceReportJsonContext : JsonSerializerContext;
