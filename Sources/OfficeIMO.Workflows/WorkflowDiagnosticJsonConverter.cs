using System.Text.Json;
using System.Text.Json.Serialization;
using System.Text.Json.Serialization.Metadata;

namespace OfficeIMO.Workflows;

/// <summary>Writes a finding in the published workflow shape: the stage has its own field, and an engine's source, location and loss are among the details.</summary>
/// <remarks>OfficeIMO.Tool compiles this file too, for the documents it writes itself.</remarks>
internal sealed class WorkflowDiagnosticJsonConverter : JsonConverter<OfficeDiagnostic> {
    internal const string Stage = "stage";
    /// <summary>Holds a converter's own fact named <c>stage</c>; the published details show it under that name.</summary>
    internal const string ReportedStage = "reportedStage";

    internal static string? StageOf(OfficeDiagnostic diagnostic) => diagnostic.Details.TryGetValue(Stage, out string? stage) ? stage : null;

    internal static SortedDictionary<string, string> DetailsOf(OfficeDiagnostic diagnostic) {
        var details = new SortedDictionary<string, string>(StringComparer.Ordinal);
        foreach (KeyValuePair<string, string> detail in diagnostic.Details) if (detail.Key != Stage) details[detail.Key == ReportedStage ? Stage : detail.Key] = detail.Value;
        if (diagnostic.Format is { } source) {
            details["source"] = source;
            details["lossKind"] = diagnostic.LossKind.ToString();
        }
        if (diagnostic.Location is { } location) details["location"] = location;
        return details;
    }

    public override OfficeDiagnostic Read(ref Utf8JsonReader reader, Type typeToConvert, JsonSerializerOptions options) =>
        throw new NotSupportedException("Workflow findings are only written.");

    public override void Write(Utf8JsonWriter writer, OfficeDiagnostic value, JsonSerializerOptions options) {
        writer.WriteStartObject();
        writer.WriteString("code", value.Code);
        writer.WriteString("message", value.Message);
        // Severity follows the document's own convention for enumerations.
        if (options.TryGetTypeInfo(typeof(OfficeDiagnosticSeverity), out JsonTypeInfo? severity)) {
            writer.WritePropertyName("severity");
            JsonSerializer.Serialize(writer, value.Severity, severity);
        } else writer.WriteString("severity", value.Severity.ToString());
        string? stage = StageOf(value);
        if (stage is not null || options.DefaultIgnoreCondition != JsonIgnoreCondition.WhenWritingNull) writer.WriteString(Stage, stage);
        writer.WriteStartObject("details");
        foreach (KeyValuePair<string, string> detail in DetailsOf(value)) writer.WriteString(detail.Key, detail.Value);
        writer.WriteEndObject();
        writer.WriteEndObject();
    }
}
