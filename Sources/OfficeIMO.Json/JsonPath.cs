using System.Globalization;
using System.Text;

namespace OfficeIMO.Json;

/// <summary>
/// A JSONPath query (RFC 9535), such as <c>$.store.book[?@.price &lt; 10].title</c>, that selects any number of values
/// from a JSON document. Names, wildcards, indexes, slices, filters and recursive descent are supported, with the
/// functions <c>length</c>, <c>count</c>, <c>match</c>, <c>search</c> and <c>value</c>.
/// </summary>
/// <remarks>
/// A query is read once and can run any number of times, also from several threads. Numbers compare exactly at any
/// precision. A run stops after 10,000,000 steps, which include
/// the values a filter compares, so a query from an untrusted source cannot run without end.
/// </remarks>
/// <example>
/// <code>
/// JsonPath cheap = JsonPath.Parse("$.store.book[?@.price &lt; 10]");
/// foreach (JsonPathMatch match in cheap.Select(JsonData.Parse(json))) Console.WriteLine(match.Path + ": " + match.Value);
/// </code>
/// </example>
public sealed class JsonPath {
    private readonly JsonPathQuery _query;
    private readonly string _text;

    private JsonPath(string text, JsonPathQuery query) {
        _text = text;
        _query = query;
    }

    /// <summary>Reads a query.</summary>
    /// <exception cref="ArgumentNullException"><paramref name="path"/> is null.</exception>
    /// <exception cref="FormatException"><paramref name="path"/> is not a valid JSONPath query; the message says where.</exception>
    public static JsonPath Parse(string path) {
        if (path is null) throw new ArgumentNullException(nameof(path));
        return new JsonPath(path, new JsonPathParser(path).ParseQuery());
    }

    /// <summary>
    /// Runs the query and returns the selected values with the path of each. They come in the order the query selects them:
    /// selectors in the order they are written, items and members in document order, slices with a negative step backwards,
    /// and with <c>..</c> a value before those below it. A value selected twice is listed twice.
    /// </summary>
    /// <exception cref="ArgumentNullException"><paramref name="data"/> is null.</exception>
    /// <exception cref="InvalidOperationException">The query needs more than 10,000,000 steps on this document.</exception>
    public IReadOnlyList<JsonPathMatch> Select(JsonData data, CancellationToken cancellationToken = default) {
        if (data is null) throw new ArgumentNullException(nameof(data));
        List<JsonPathNode> nodes = new JsonPathEvaluation(data, cancellationToken).Run(_query, new JsonPathNode(data, null));
        var matches = new JsonPathMatch[nodes.Count];
        for (int i = 0; i < matches.Length; i++) matches[i] = new JsonPathMatch(nodes[i]);
        return Array.AsReadOnly(matches);
    }

    /// <summary>Gets the query as it was written.</summary>
    public override string ToString() => _text;
}

/// <summary>A value a <see cref="JsonPath"/> query selected.</summary>
public sealed class JsonPathMatch {
    private readonly JsonPathNode _node;

    internal JsonPathMatch(JsonPathNode node) => _node = node;

    /// <summary>Gets the selected value.</summary>
    public JsonData Value => _node.Value;

    /// <summary>Gets the normalized path (RFC 9535) that addresses only this value, such as <c>$['store']['book'][0]</c>.</summary>
    public string Path => JsonPathLocation.Format(_node.Location);

    /// <summary>Gets the JSON Pointer (RFC 6901) of the value, such as <c>/store/book/0</c>.</summary>
    public string Pointer => JsonPointerPath.Format(_node.Location);
}

/// <summary>A value and where it is; the location is written out only when someone reads it.</summary>
internal readonly struct JsonPathNode {
    public JsonPathNode(JsonData value, JsonPointerPath? location) {
        Value = value;
        Location = location;
    }

    public JsonData Value { get; }
    public JsonPointerPath? Location { get; }
}

/// <summary>Writes normalized paths (RFC 9535 section 2.7).</summary>
internal static class JsonPathLocation {
    public static string Format(JsonPointerPath? location) {
        var text = new StringBuilder("$");
        foreach (JsonPointerPath segment in JsonPointerPath.Segments(location)) {
            text.Append('[');
            if (segment.Name is { } name) AppendName(text, name);
            else text.Append(segment.Index.ToString(CultureInfo.InvariantCulture));
            text.Append(']');
        }
        return text.ToString();
    }

    private static void AppendName(StringBuilder text, string name) {
        text.Append('\'');
        foreach (char c in name) {
            switch (c) {
                case '\b': text.Append("\\b"); break;
                case '\t': text.Append("\\t"); break;
                case '\n': text.Append("\\n"); break;
                case '\f': text.Append("\\f"); break;
                case '\r': text.Append("\\r"); break;
                case '\'': text.Append("\\'"); break;
                case '\\': text.Append("\\\\"); break;
                default:
                    if (c < ' ') text.Append("\\u").Append(((int)c).ToString("x4", CultureInfo.InvariantCulture));
                    else text.Append(c);
                    break;
            }
        }
        text.Append('\'');
    }
}
