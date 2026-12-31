using System.Text.Json;
using System.Text.Json.Serialization;

namespace OfficeIMO.Reader;

/// <summary>Deterministic JSON serialization for structured extraction results.</summary>
public static class OfficeDocumentStructuredExtractionJson {
    /// <summary>Serializes a current structured extraction result.</summary>
    public static string ToJson(this OfficeDocumentStructuredExtractionResult result, bool indented = false) {
        ArgumentNullException.ThrowIfNull(result);
        if (!string.Equals(result.SchemaId, OfficeDocumentStructuredExtractionSchema.Id, StringComparison.Ordinal) ||
            result.SchemaVersion != OfficeDocumentStructuredExtractionSchema.Version) {
            throw new InvalidOperationException(
                $"Structured extraction schema '{result.SchemaId}' version {result.SchemaVersion} is not supported.");
        }
        return JsonSerializer.Serialize(result, ReaderJsonSerializerContext.GetTypeInfo<OfficeDocumentStructuredExtractionResult>(CreateOptions(indented)));
    }

    private static JsonSerializerOptions CreateOptions(bool indented) {
        var options = new JsonSerializerOptions {
            DefaultIgnoreCondition = JsonIgnoreCondition.WhenWritingNull,
            PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
            WriteIndented = indented,
            Converters = { ReaderJsonNumberConverter.Instance }
        };
        return options;
    }
}
