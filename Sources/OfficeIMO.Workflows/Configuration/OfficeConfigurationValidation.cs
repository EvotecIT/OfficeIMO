using System.Text;
using OfficeIMO.Json;
using OfficeIMO.Toml;
using OfficeIMO.Yaml;

namespace OfficeIMO.Workflows.Configuration;

/// <summary>Loads an explicit local JSON Schema and validates configuration documents in source order.</summary>
public static class OfficeConfigurationValidation {
    private const int MaximumSchemaBytes = 16 * 1024 * 1024;

    /// <summary>
    /// Loads a JSON Schema from a local file of at most 16 MiB, whose extension can also be <c>.jsonc</c> or <c>.json5</c>. References within the schema are resolved
    /// automatically. References to other resources are reported by validation unless resolved by a caller-supplied schema.
    /// </summary>
    public static JsonSchema LoadSchema(string path) {
        using FileStream stream = File.OpenRead(path);
        if (stream.Length > MaximumSchemaBytes) throw new InvalidDataException("The JSON Schema exceeds the 16 MiB input limit.");

        using var reader = new StreamReader(stream, new UTF8Encoding(false, true), detectEncodingFromByteOrderMarks: true);
        return JsonSchema.From(JsonData.Parse(reader.ReadToEnd(), JsonSyntaxes.FromPath(path)), new JsonSchemaOptions { BaseUri = new Uri(Path.GetFullPath(path)).AbsoluteUri });
    }

    /// <summary>Validates each YAML document in the stream. Results are ordered by document position.</summary>
    public static IReadOnlyList<JsonSchemaValidationResult> Validate(YamlDocument document, JsonSchema schema, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(document);
        return document.ValidateAll(schema, cancellationToken);
    }

    /// <summary>Validates a TOML document and returns its single result.</summary>
    public static IReadOnlyList<JsonSchemaValidationResult> Validate(TomlDocument document, JsonSchema schema, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(document);
        cancellationToken.ThrowIfCancellationRequested();
        return new[] { document.Validate(schema) };
    }
}
