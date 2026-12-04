using OfficeIMO.Json;

namespace OfficeIMO.Yaml;

public sealed partial class YamlDocument {
    /// <summary>
    /// Converts the first document's root to the JSON data model, with source positions; an empty stream converts to
    /// null. See <see cref="YamlNode.ToJsonData"/>.
    /// </summary>
    /// <exception cref="InvalidOperationException">The value nests deeper than 512 levels.</exception>
    public JsonData ToJsonData() => YamlJsonData.Convert(Root);

    /// <summary>
    /// Validates the first document's root against a JSON Schema. Findings identify failing values by pointer, line and
    /// column. Schema validation reads timestamps, custom-tagged scalars and malformed tagged scalars as strings.
    /// Projection failures such as non-string mapping keys prevent evaluation. Use <see cref="ValidateAll"/> to check
    /// every document.
    /// </summary>
    /// <exception cref="ArgumentNullException"><paramref name="schema"/> is null.</exception>
    public JsonSchemaValidationResult Validate(JsonSchema schema) {
        if (schema is null) throw new ArgumentNullException(nameof(schema));
        return YamlJsonData.Validate(Root, schema);
    }

    /// <summary>
    /// Validates each document in this YAML stream independently against a JSON Schema. Results follow source order,
    /// one per document, and are empty for an empty stream. Finding lines and columns refer to the full input stream.
    /// </summary>
    /// <param name="schema">The schema applied to each document.</param>
    /// <param name="cancellationToken">A token checked during projection and between documents.</param>
    /// <exception cref="ArgumentNullException"><paramref name="schema"/> is null.</exception>
    /// <exception cref="OperationCanceledException">Cancellation was requested.</exception>
    public IReadOnlyList<JsonSchemaValidationResult> ValidateAll(JsonSchema schema, CancellationToken cancellationToken = default) {
        if (schema is null) throw new ArgumentNullException(nameof(schema));
        cancellationToken.ThrowIfCancellationRequested();
        var results = new JsonSchemaValidationResult[_parts.Count];
        for (int i = 0; i < results.Length; i++) {
            results[i] = YamlJsonData.Validate(_parts[i].Root, schema, cancellationToken);
        }
        return Array.AsReadOnly(results);
    }
}
