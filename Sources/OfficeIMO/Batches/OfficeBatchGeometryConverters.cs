using System.Text.Json;
using System.Text.Json.Serialization;
using OfficeIMO.Pdf;

namespace OfficeIMO;

// Keep persistence in the batch owner; PDF geometry has no JSON runtime requirement.
internal sealed class OfficeBatchPageSizeConverter : JsonConverter<OfficePageSize> {
    public override OfficePageSize Read(ref Utf8JsonReader reader, Type typeToConvert, JsonSerializerOptions options) {
        using var document = JsonDocument.ParseValue(ref reader);
        var root = document.RootElement;
        RequireProperties(root, "width", "height");
        return new OfficePageSize(OfficeLength.Points(root.GetProperty("width").GetDouble()),
            OfficeLength.Points(root.GetProperty("height").GetDouble()));
    }

    public override void Write(Utf8JsonWriter writer, OfficePageSize value, JsonSerializerOptions options) {
        writer.WriteStartObject();
        writer.WriteNumber("width", value.Width.ToPoints());
        writer.WriteNumber("height", value.Height.ToPoints());
        writer.WriteEndObject();
    }

    internal static void RequireProperties(JsonElement root, params string[] names) {
        if (root.ValueKind != JsonValueKind.Object || root.EnumerateObject().Count() != names.Length ||
            names.Any(name => !root.TryGetProperty(name, out var value) || value.ValueKind != JsonValueKind.Number))
            throw new JsonException("Saved page geometry requires exactly its named numeric dimensions.");
    }
}

internal sealed class OfficeBatchPageMarginsConverter : JsonConverter<OfficeInsets> {
    public override OfficeInsets Read(ref Utf8JsonReader reader, Type typeToConvert, JsonSerializerOptions options) {
        using var document = JsonDocument.ParseValue(ref reader);
        var root = document.RootElement;
        OfficeBatchPageSizeConverter.RequireProperties(root, "left", "top", "right", "bottom");
        return new OfficeInsets(OfficeLength.Points(root.GetProperty("left").GetDouble()),
            OfficeLength.Points(root.GetProperty("top").GetDouble()),
            OfficeLength.Points(root.GetProperty("right").GetDouble()),
            OfficeLength.Points(root.GetProperty("bottom").GetDouble()));
    }

    public override void Write(Utf8JsonWriter writer, OfficeInsets value, JsonSerializerOptions options) {
        writer.WriteStartObject();
        writer.WriteNumber("left", value.Left.ToPoints());
        writer.WriteNumber("top", value.Top.ToPoints());
        writer.WriteNumber("right", value.Right.ToPoints());
        writer.WriteNumber("bottom", value.Bottom.ToPoints());
        writer.WriteEndObject();
    }
}
