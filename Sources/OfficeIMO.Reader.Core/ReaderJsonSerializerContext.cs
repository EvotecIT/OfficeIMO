using System.Text.Json;
using System.Text.Json.Serialization;
using System.Text.Json.Serialization.Metadata;

namespace OfficeIMO.Reader;

[JsonSourceGenerationOptions(
    DefaultIgnoreCondition = JsonIgnoreCondition.WhenWritingNull,
    GenerationMode = JsonSourceGenerationMode.Metadata,
    PropertyNamingPolicy = JsonKnownNamingPolicy.CamelCase,
    UseStringEnumConverter = true)]
[JsonSerializable(typeof(OfficeDocumentReadResult))]
[JsonSerializable(typeof(ReaderChunkHierarchyResult))]
[JsonSerializable(typeof(OfficeDocumentStructuredExtractionResult))]
internal sealed partial class ReaderJsonSerializerContext : JsonSerializerContext {
    /// <summary>The contract of a transport type with these options. A table lists its merged cells only when it has any.</summary>
    internal static JsonTypeInfo<T> GetTypeInfo<T>(JsonSerializerOptions options) {
        options.TypeInfoResolver = Default.WithAddedModifier(static type => {
            if (type.Type != typeof(ReaderTable)) return;
            foreach (JsonPropertyInfo property in type.Properties) {
                if (property.PropertyType == typeof(IReadOnlyList<ReaderTableMergedCell>)) {
                    property.ShouldSerialize = static (_, value) => value is IReadOnlyList<ReaderTableMergedCell> { Count: > 0 };
                }
            }
        });
        return (JsonTypeInfo<T>)options.GetTypeInfo(typeof(T));
    }
}
