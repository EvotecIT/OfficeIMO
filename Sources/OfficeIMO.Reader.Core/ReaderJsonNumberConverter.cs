using System.Text.Json;
using System.Text.Json.Serialization;

namespace OfficeIMO.Reader;

/// <summary>Writes infinity and NaN, which JSON cannot represent, as null and reads null back as NaN.</summary>
internal sealed class ReaderJsonNumberConverter : JsonConverter<double> {
    internal static readonly ReaderJsonNumberConverter Instance = new();

    public override double Read(ref Utf8JsonReader reader, Type typeToConvert, JsonSerializerOptions options) =>
        reader.TokenType == JsonTokenType.Null ? double.NaN : reader.GetDouble();

    public override void Write(Utf8JsonWriter writer, double value, JsonSerializerOptions options) =>
        ReaderJsonWriter.WriteNumberValue(writer, value);
}
