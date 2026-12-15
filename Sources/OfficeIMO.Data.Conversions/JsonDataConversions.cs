using OfficeIMO.Core.Internal;
using System.Text.Json.Nodes;
using OfficeIMO.Json;
using System.Xml.Linq;
using OfficeIMO.Csv;
using OfficeIMO.Toml;
using OfficeIMO.Yaml;

namespace OfficeIMO.Data.Conversions;

/// <summary>
/// Converts a <see cref="JsonNode"/> to JSON Lines, CSV or TSV, XML, YAML and TOML, and between <see cref="JsonNode"/>
/// and the <see cref="JsonData"/> model the YAML and TOML documents and <see cref="JsonSchema"/> use.
/// </summary>
public static class JsonDataConversions {
    /// <summary>Writes the value as JSON Lines: one line per item of a root array, otherwise one line.</summary>
    public static OfficeConversionReport SaveAsJsonLines(this JsonNode? node, string path, DataConversionOptions? options = null, CancellationToken cancellationToken = default) =>
        DataConversionPublishing.SaveAs(Open(node), 1, DataFormat.Json, DataFormat.JsonLines, path, options, cancellationToken);

    /// <summary>Writes the value as JSON Lines to a stream, which stays open.</summary>
    public static OfficeConversionReport SaveAsJsonLines(this JsonNode? node, Stream stream, DataConversionOptions? options = null, CancellationToken cancellationToken = default) =>
        DataConversionPublishing.SaveAs(Open(node), 1, DataFormat.Json, DataFormat.JsonLines, stream, options, cancellationToken);

    /// <summary>Returns the rows of the value as CSV: see <see cref="StructuredDataReader"/> for how rows and columns are found.</summary>
    public static CsvDocument ToCsv(this JsonNode? node, DataConversionOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => ToCsv(node, options, out report, cancellationToken));

    /// <summary>Returns the rows of the value as CSV, with the conversion report.</summary>
    internal static CsvDocument ToCsv(this JsonNode? node, DataConversionOptions? options, out OfficeConversionReport report, CancellationToken cancellationToken = default) =>
        DataConversionPublishing.ToCsv(Open(node), 1, DataFormat.Json, options, out report, cancellationToken);

    /// <summary>Writes the rows of the value as CSV, or as TSV when the path ends in <c>.tsv</c> or <c>.tab</c>.</summary>
    public static OfficeConversionReport SaveAsCsv(this JsonNode? node, string path, DataConversionOptions? options = null, CancellationToken cancellationToken = default) =>
        DataConversionPublishing.SaveAs(Open(node), 1, DataFormat.Json, DataFormat.Csv, path, options, cancellationToken);

    /// <summary>Writes the rows of the value as CSV to a stream, which stays open.</summary>
    public static OfficeConversionReport SaveAsCsv(this JsonNode? node, Stream stream, DataConversionOptions? options = null, CancellationToken cancellationToken = default) =>
        DataConversionPublishing.SaveAs(Open(node), 1, DataFormat.Json, DataFormat.Csv, stream, options, cancellationToken);

    /// <summary>Returns the value as XML.</summary>
    public static XDocument ToXml(this JsonNode? node, DataConversionOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => ToXml(node, options, out report, cancellationToken));

    /// <summary>Returns the value as XML, with the conversion report.</summary>
    internal static XDocument ToXml(this JsonNode? node, DataConversionOptions? options, out OfficeConversionReport report, CancellationToken cancellationToken = default) =>
        DataConversionPublishing.ToXml(Open(node), 1, DataFormat.Json, options, out report, cancellationToken);

    /// <summary>Writes the value as XML.</summary>
    public static OfficeConversionReport SaveAsXml(this JsonNode? node, string path, DataConversionOptions? options = null, CancellationToken cancellationToken = default) =>
        DataConversionPublishing.SaveAs(Open(node), 1, DataFormat.Json, DataFormat.Xml, path, options, cancellationToken);

    /// <summary>Writes the value as UTF-8 XML to a stream, which stays open.</summary>
    public static OfficeConversionReport SaveAsXml(this JsonNode? node, Stream stream, DataConversionOptions? options = null, CancellationToken cancellationToken = default) =>
        DataConversionPublishing.SaveAs(Open(node), 1, DataFormat.Json, DataFormat.Xml, stream, options, cancellationToken);

    /// <summary>Returns the value as a YAML document. Strings that a YAML 1.1 reader could take for another type are quoted.</summary>
    public static YamlDocument ToYaml(this JsonNode? node, DataConversionOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => ToYaml(node, options, out report, cancellationToken));

    /// <summary>Returns the value as a YAML document, with the conversion report.</summary>
    internal static YamlDocument ToYaml(this JsonNode? node, DataConversionOptions? options, out OfficeConversionReport report, CancellationToken cancellationToken = default) =>
        DataConversionPublishing.ToYaml(Open(node), 1, DataFormat.Json, options, out report, cancellationToken);

    /// <summary>Writes the value as YAML.</summary>
    public static OfficeConversionReport SaveAsYaml(this JsonNode? node, string path, DataConversionOptions? options = null, CancellationToken cancellationToken = default) =>
        DataConversionPublishing.SaveAs(Open(node), 1, DataFormat.Json, DataFormat.Yaml, path, options, cancellationToken);

    /// <summary>Writes the value as UTF-8 YAML to a stream, which stays open.</summary>
    public static OfficeConversionReport SaveAsYaml(this JsonNode? node, Stream stream, DataConversionOptions? options = null, CancellationToken cancellationToken = default) =>
        DataConversionPublishing.SaveAs(Open(node), 1, DataFormat.Json, DataFormat.Yaml, stream, options, cancellationToken);

    /// <summary>Returns the value as a TOML document. Nulls are omitted and a root that is not an object is wrapped in <see cref="DataConversionOptions.RootName"/>; both are reported.</summary>
    public static TomlDocument ToToml(this JsonNode? node, DataConversionOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => ToToml(node, options, out report, cancellationToken));

    /// <summary>Returns the value as a TOML document, with the conversion report.</summary>
    internal static TomlDocument ToToml(this JsonNode? node, DataConversionOptions? options, out OfficeConversionReport report, CancellationToken cancellationToken = default) =>
        DataConversionPublishing.ToToml(Open(node), 1, DataFormat.Json, options, out report, cancellationToken);

    /// <summary>Writes the value as TOML.</summary>
    public static OfficeConversionReport SaveAsToml(this JsonNode? node, string path, DataConversionOptions? options = null, CancellationToken cancellationToken = default) =>
        DataConversionPublishing.SaveAs(Open(node), 1, DataFormat.Json, DataFormat.Toml, path, options, cancellationToken);

    /// <summary>Writes the value as UTF-8 TOML to a stream, which stays open.</summary>
    public static OfficeConversionReport SaveAsToml(this JsonNode? node, Stream stream, DataConversionOptions? options = null, CancellationToken cancellationToken = default) =>
        DataConversionPublishing.SaveAs(Open(node), 1, DataFormat.Json, DataFormat.Toml, stream, options, cancellationToken);

    private const int MaxDepth = 512;

    /// <summary>
    /// Converts a value of the JSON data model, such as <see cref="YamlDocument.ToJsonData"/> returns, to a
    /// <see cref="JsonNode"/>; a JSON null becomes <see langword="null"/>. Numbers keep their exact value, however large; infinite and
    /// NaN numbers, which JSON cannot hold, become strings.
    /// </summary>
    /// <exception cref="ArgumentNullException"><paramref name="data"/> is null.</exception>
    /// <exception cref="InvalidOperationException">The value nests deeper than 512 levels.</exception>
    public static JsonNode? ToJsonNode(this JsonData data) {
        if (data is null) throw new ArgumentNullException(nameof(data));
        return ToNode(data, 0);
    }

    /// <summary>
    /// Converts a <see cref="JsonNode"/> to the JSON data model, which <see cref="JsonSchema"/> validates; a
    /// <see langword="null"/> node is a JSON null. Numbers keep their exact value.
    /// </summary>
    /// <exception cref="InvalidOperationException">The value nests deeper than 512 levels.</exception>
    public static JsonData ToJsonData(this JsonNode? node) => ToData(node, 0);

    private static JsonNode? ToNode(JsonData data, int depth) {
        if (depth > MaxDepth) throw TooDeep();
        switch (data.Kind) {
            case JsonDataKind.Null:
                return null;
            case JsonDataKind.Boolean:
                return JsonValue.Create(data.GetBoolean());
            case JsonDataKind.String:
                return JsonValue.Create(data.GetString());
            case JsonDataKind.Number:
                // The data model writes the exact number, or a string for one JSON cannot hold.
                return JsonNode.Parse(data.ToString());
            case JsonDataKind.Array: {
                var array = new JsonArray();
                foreach (JsonData item in data.Items) array.Add(ToNode(item, depth + 1));
                return array;
            }
            default: {
                var json = new JsonObject();
                foreach (KeyValuePair<string, JsonData> property in data.Properties) json[property.Key] = ToNode(property.Value, depth + 1);
                return json;
            }
        }
    }

    private static JsonData ToData(JsonNode? node, int depth) {
        if (depth > MaxDepth) throw TooDeep();
        switch (node) {
            case null:
                return JsonData.CreateNull();
            case JsonArray array: {
                var items = new List<JsonData>(array.Count);
                foreach (JsonNode? item in array) items.Add(ToData(item, depth + 1));
                return JsonData.CreateArray(items);
            }
            case JsonObject json: {
                var properties = new List<KeyValuePair<string, JsonData>>(json.Count);
                foreach (KeyValuePair<string, JsonNode?> property in json) properties.Add(new KeyValuePair<string, JsonData>(property.Key, ToData(property.Value, depth + 1)));
                return JsonData.CreateObject(properties);
            }
            default:
                switch (node.GetValueKind()) {
                    case JsonValueKind.String:
                        return JsonData.CreateString(StringOf(node));
                    case JsonValueKind.Array:
                    case JsonValueKind.Object:
                        // A JsonValue can hold an array or dictionary; its JSON text converts like the matching node.
                        return ToData(JsonNode.Parse(node.ToJsonString()), depth);
                    case JsonValueKind.True:
                        return JsonData.CreateBoolean(true);
                    case JsonValueKind.False:
                        return JsonData.CreateBoolean(false);
                    case JsonValueKind.Number:
                        return JsonData.ParseNumber(node.ToJsonString());
                    default:
                        return JsonData.CreateNull();
                }
        }
    }

    /// <summary>
    /// The string of a string-kind node. A node created from a value such as a DateTime or Guid holds that value, not a
    /// string, so its JSON text gives the string.
    /// </summary>
    private static string StringOf(JsonNode node) {
        if (node is JsonValue value && value.TryGetValue(out string? text)) return text;
        using JsonDocument document = JsonDocument.Parse(node.ToJsonString());
        return document.RootElement.GetString()!;
    }

    private static InvalidOperationException TooDeep() =>
        new InvalidOperationException("The JSON value nests deeper than " + MaxDepth.ToString(CultureInfo.InvariantCulture) + " levels.");

    internal static DataConversionPublishing.ReaderFactory Open(JsonNode? node) =>
        context => new JsonEventReader(DataConversionPublishing.Serialize(node), jsonLines: false, context, leaveOpen: false);
}
