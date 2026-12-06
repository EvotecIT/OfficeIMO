using System.Globalization;
using System.Text;
using OfficeIMO.Json;
using OfficeIMO.Query;

namespace OfficeIMO.Tool.Commands.Query;

/// <summary>Exposes positioned JSON data to the same query evaluator used by TOML and YAML.</summary>
internal sealed class JsonQueryAdapter : IQueryAdapter<JsonData> {
    private static readonly JsonQueryAdapter Instance = new();

    internal static IReadOnlyList<QueryMatch<JsonData>> Query(JsonData root, string query) {
        List<QueryMatch<JsonData>> matches = StructuredQuery.Parse(query, "JSON")
            .Evaluate(Instance, [new QueryMatch<JsonData>(root, string.Empty)], 0);
        for (int i = 0; i < matches.Count; i++) {
            if (matches[i].Path.Length == 0) matches[i] = new QueryMatch<JsonData>(matches[i].Node, "$");
        }
        return matches;
    }

    public bool IsReference(JsonData node) => false;

    public QueryNodeKind GetKind(JsonData node) => node.Kind switch {
        JsonDataKind.Object => QueryNodeKind.Mapping,
        JsonDataKind.Array => QueryNodeKind.Sequence,
        _ => QueryNodeKind.Scalar
    };

    public JsonData? GetMember(JsonData node, string key) => node.TryGetProperty(key, out JsonData value) ? value : null;

    public int GetCount(JsonData node) => node.Items.Count;

    public JsonData GetItem(JsonData node, int index) => node.Items[index];

    public void AddChildren(JsonData node, bool written, List<QueryChild<JsonData>> children) {
        foreach (KeyValuePair<string, JsonData> property in node.Properties) {
            children.Add(new QueryChild<JsonData>(property.Key, property.Value));
        }
        for (int i = 0; i < node.Items.Count; i++) {
            children.Add(new QueryChild<JsonData>(i, node.Items[i]));
        }
    }

    public bool TryGetScalar(JsonData node, out QueryScalar value) {
        value = node.Kind switch {
            JsonDataKind.Null => QueryScalar.Null,
            JsonDataKind.Boolean => QueryScalar.FromBoolean(node.GetBoolean()),
            JsonDataKind.Number => QueryScalar.FromNumber(node),
            JsonDataKind.String => QueryScalar.FromString(node.GetString()),
            _ => default
        };
        return node.Kind is not (JsonDataKind.Array or JsonDataKind.Object);
    }

    public string AppendKey(string path, string key) {
        if (key.Length == 0 || key[0] == '$' || key == "*" || key.Any(static character =>
            character is '.' or '[' or ']' or '"' or '\\' || char.IsWhiteSpace(character) || char.IsControl(character))) {
            var quoted = new StringBuilder(path).Append('[');
            JsonData.WriteString(quoted, key, int.MaxValue);
            return quoted.Append(']').ToString();
        }
        return path.Length == 0 ? key : path + "." + key;
    }

    public string AppendIndex(string path, int index) => path + "[" + index.ToString(CultureInfo.InvariantCulture) + "]";
}
