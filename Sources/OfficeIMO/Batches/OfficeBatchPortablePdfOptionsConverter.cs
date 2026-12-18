using System.Text.Json;
using System.Text.Json.Serialization;
using OfficeIMO.Pdf;

namespace OfficeIMO;

/// <summary>
/// Saves the portable part of nested PDF writer settings: document metadata, the resource policy, the body font family
/// and the text fallbacks.
/// <see cref="OfficeBatchPortableSettings"/> rejects any other change before a batch is saved.
/// </summary>
internal sealed class OfficeBatchPortablePdfOptionsConverter : JsonConverter<PdfCreateOptions> {
    public override PdfCreateOptions Read(ref Utf8JsonReader reader, Type typeToConvert, JsonSerializerOptions options) {
        if (reader.TokenType != JsonTokenType.StartObject) throw new JsonException("Expected PDF settings.");
        var result = new PdfCreateOptions();
        while (reader.Read() && reader.TokenType != JsonTokenType.EndObject) {
            string name = reader.GetString() ?? string.Empty;
            reader.Read();
            if (name == "metadata") {
                result.Properties = JsonSerializer.Deserialize(ref reader, (System.Text.Json.Serialization.Metadata.JsonTypeInfo<PdfDocumentProperties>)options.GetTypeInfo(typeof(PdfDocumentProperties)))
                    ?? new PdfDocumentProperties();
            } else if (name == "resourcePolicy") {
                result.ResourcePolicy = JsonSerializer.Deserialize(ref reader, (System.Text.Json.Serialization.Metadata.JsonTypeInfo<PdfResourcePolicy>)options.GetTypeInfo(typeof(PdfResourcePolicy)))
                    ?? throw new JsonException("The PDF resource policy cannot be null.");
            } else if (name == "fontFamily") {
                result.FontFamily = reader.TokenType == JsonTokenType.Null ? null : reader.GetString();
            } else if (name == "textFallbacks") {
                result.TextFallbacks = (PdfTextFallbackFeatures)Enum.Parse(typeof(PdfTextFallbackFeatures),
                    reader.GetString() ?? throw new JsonException("The PDF text fallbacks cannot be null."));
            } else {
                throw new JsonException("Saved PDF settings support only metadata, resourcePolicy, fontFamily and textFallbacks.");
            }
        }
        return result;
    }

    public override void Write(Utf8JsonWriter writer, PdfCreateOptions value, JsonSerializerOptions options) {
        writer.WriteStartObject();
        writer.WritePropertyName("metadata");
        JsonSerializer.Serialize(writer, value.Properties, (System.Text.Json.Serialization.Metadata.JsonTypeInfo<PdfDocumentProperties>)options.GetTypeInfo(typeof(PdfDocumentProperties)));
        writer.WritePropertyName("resourcePolicy");
        JsonSerializer.Serialize(writer, value.ResourcePolicy, (System.Text.Json.Serialization.Metadata.JsonTypeInfo<PdfResourcePolicy>)options.GetTypeInfo(typeof(PdfResourcePolicy)));
        if (value.FontFamily != null) writer.WriteString("fontFamily", value.FontFamily);
        writer.WriteString("textFallbacks", value.TextFallbacks.ToString());
        writer.WriteEndObject();
    }
}
