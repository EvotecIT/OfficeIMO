using System.Text.Json;
using System.Text.Json.Serialization;
using OfficeIMO.Provenance;

namespace OfficeIMO.Workflows;

/// <summary>Canonical versioned hidden-data report transport, shared by the CLI, the MCP tools and the browser.</summary>
public static class OfficeHiddenDataReportSerializer {
    /// <summary>The schema identifier carried by every serialized report.</summary>
    public const string Schema = "officeimo.hidden-data.result.v1";

    /// <summary>Serializes a report as camel-case JSON with string enums.</summary>
    /// <param name="report">The inspection or removal report.</param>
    /// <param name="sourceName">The inspected file name or path.</param>
    /// <param name="outputName">The cleaned copy's name or path, when the report comes from removal.</param>
    public static string Serialize(OfficeHiddenDataReport report, string sourceName, string? outputName = null) =>
        JsonSerializer.Serialize(Create(report, sourceName, outputName), HiddenDataReportJsonContext.Default.OfficeHiddenDataReportDocument);

    /// <summary>Creates the transport document for a report.</summary>
    public static OfficeHiddenDataReportDocument Create(OfficeHiddenDataReport report, string sourceName, string? outputName = null) {
        ArgumentNullException.ThrowIfNull(report);
        return new OfficeHiddenDataReportDocument(Schema, outputName == null ? "inspect" : "remove", report.Format, sourceName, outputName, report.Changed,
            report.Findings.Select(finding => new OfficeHiddenDataReportDocument.Finding(
                finding.Kind.ToString(), finding.Outcome.ToString(), finding.Scope.ToString(), finding.Reason == OfficeHiddenDataReason.None ? null : finding.Reason.ToString(),
                finding.Location, finding.Part, finding.Description, finding.Value, finding.Note, finding.Provenance?.Carrier.ToString(),
                finding.Provenance?.Carrier == OfficeProvenanceCarrierKind.IptcDigitalSourceType ? finding.Provenance.DigitalSourceKind.ToString() : null))
            .ToArray());
    }
}

/// <summary>The published JSON document for one hidden-data inspection or removal, as written by <see cref="OfficeHiddenDataReportSerializer"/>. Enum values are carried by name.</summary>
/// <param name="Schema">Schema identifier and version.</param>
/// <param name="Operation">inspect or remove.</param>
/// <param name="Format">Document format.</param>
/// <param name="Source">Inspected file name or path.</param>
/// <param name="Output">The cleaned copy's name or path, for a removal.</param>
/// <param name="Changed">Whether anything was removed.</param>
/// <param name="Findings">Hidden data found, with what happened to it.</param>
public sealed record OfficeHiddenDataReportDocument(string Schema, string Operation, string Format, string Source, string? Output, bool Changed,
    IReadOnlyList<OfficeHiddenDataReportDocument.Finding> Findings) {

    /// <summary>One item of hidden data.</summary>
    /// <param name="Kind">Kind of data.</param>
    /// <param name="Outcome">What happened to it.</param>
    /// <param name="Scope">Whether it belongs to the document or to embedded content.</param>
    /// <param name="Reason">Why it was kept, when it was.</param>
    /// <param name="Location">Where it is in the document.</param>
    /// <param name="Part">Package part that holds it.</param>
    /// <param name="Description">Readable description.</param>
    /// <param name="Value">The hidden value, when it is short text.</param>
    /// <param name="Note">Additional advice.</param>
    /// <param name="ProvenanceCarrier">Carrier kind, for a provenance item.</param>
    /// <param name="DigitalSourceKind">Declared digital source, when the item states one.</param>
    public sealed record Finding(string Kind, string Outcome, string Scope, string? Reason, string Location, string? Part,
        string Description, string? Value, string? Note, string? ProvenanceCarrier, string? DigitalSourceKind);
}

[JsonSourceGenerationOptions(PropertyNamingPolicy = JsonKnownNamingPolicy.CamelCase,
    DefaultIgnoreCondition = JsonIgnoreCondition.WhenWritingNull, GenerationMode = JsonSourceGenerationMode.Metadata)]
[JsonSerializable(typeof(OfficeHiddenDataReportDocument))]
internal sealed partial class HiddenDataReportJsonContext : JsonSerializerContext;
