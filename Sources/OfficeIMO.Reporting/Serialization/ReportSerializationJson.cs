using OfficeIMO.Json;

namespace OfficeIMO.Reporting.Serialization;

internal static class ReportSerializationJson {
    internal const string Format = "OfficeIMO.Reporting";
    internal const int SchemaVersion = 0;
    private const int MaxCharacters = 4_000_000;

    internal static JsonData Read(string document, JsonSchema schema) {
        ArgumentNullException.ThrowIfNull(document);
        CheckLength(document);
        JsonData value;
        try {
            value = JsonData.ParseWithUniquePropertyNames(document);
        } catch (FormatException exception) {
            throw new ReportException("REPORT_EXCHANGE_INVALID", "Report", "The report exchange document is not valid JSON.", exception);
        }
        Validate(value, schema);
        return value;
    }

    internal static string Write(JsonData value, JsonSchema schema) {
        Validate(value, schema);
        string document = value.ToString(MaxCharacters + 1);
        CheckLength(document);
        return document;
    }

    private static void CheckLength(string document) {
        if (document.Length > MaxCharacters) throw Invalid("Report", "The report exchange document exceeds its input limit.");
    }

    private static void Validate(JsonData value, JsonSchema schema) {
        var validation = schema.Validate(value);
        if (!validation.IsValid) {
            var finding = validation.Findings[0];
            throw Invalid(finding.InstancePath, finding.Message);
        }
    }

    internal static JsonData Property(JsonData node, string name) =>
        node.TryGetProperty(name, out var value) ? value : throw Invalid(name, "The report exchange property is missing.");

    internal static string String(JsonData node, string name) => Property(node, name).GetString();
    internal static string? OptionalString(JsonData node, string name) {
        var value = Property(node, name);
        return value.Kind == JsonDataKind.Null ? null : value.GetString();
    }

    internal static int Integer(JsonData node, string name) => checked((int)Property(node, name).GetDouble());

    internal static double CheckedNumber(JsonData number) {
        double value = number.GetDouble();
        return !double.IsInfinity(value) && !double.IsNaN(value) ? value : throw Invalid("Number", "A report value must be finite.");
    }

    internal static double? OptionalNumber(JsonData node, string name) {
        var value = Property(node, name);
        return value.Kind == JsonDataKind.Null ? null : CheckedNumber(value);
    }

    internal static JsonData Text(string value) => JsonData.CreateString(value);
    internal static JsonData NullableText(string? value) => value is null ? JsonData.CreateNull() : Text(value);
    internal static JsonData Number(double value) => JsonData.CreateNumber(value);
    internal static JsonData Array<T>(IEnumerable<T> values, Func<T, JsonData> map) => JsonData.CreateArray(values.Select(map));
    internal static JsonData Object(params (string Name, JsonData Value)[] properties) =>
        JsonData.CreateObject(properties.Select(pair => new KeyValuePair<string, JsonData>(pair.Name, pair.Value)));

    internal static ReportException Invalid(string path, string message) => new("REPORT_EXCHANGE_INVALID", path, message);
}
