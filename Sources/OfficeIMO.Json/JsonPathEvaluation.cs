using System.Globalization;
using System.Text.RegularExpressions;

namespace OfficeIMO.Json;

/// <summary>Runs a query on one document.</summary>
internal sealed class JsonPathEvaluation {
    private const long MaxSteps = 10_000_000;
    private readonly JsonData _root;
    private readonly CancellationToken _cancellationToken;
    private Dictionary<string, Regex?>? _patterns;
    private readonly Action<long> _charge;
    private long _steps;

    public JsonPathEvaluation(JsonData root, CancellationToken cancellationToken) {
        _root = root;
        _cancellationToken = cancellationToken;
        _charge = Step;
        cancellationToken.ThrowIfCancellationRequested();
    }

    public List<JsonPathNode> Run(JsonPathQuery query, JsonPathNode start) {
        var nodes = new List<JsonPathNode> { start };
        foreach (JsonPathSegment segment in query.Segments) {
            var next = new List<JsonPathNode>();
            foreach (JsonPathNode node in nodes) {
                if (segment.Descendant) Descend(segment, node, next);
                else Select(segment, node, next);
            }
            nodes = next;
            if (nodes.Count == 0) break;
        }
        return nodes;
    }

    private void Step() => Step(1);

    private void Step(long count) {
        long before = _steps;
        _steps += count;
        if (_steps > MaxSteps) throw new InvalidOperationException("The query needs more than " + MaxSteps.ToString("N0", CultureInfo.InvariantCulture) + " steps on this document.");
        if (_steps >> 10 != before >> 10) _cancellationToken.ThrowIfCancellationRequested();
    }

    /// <summary>Applies a segment to a value and everything below it, parents first. Data nests at most 1024 levels.</summary>
    private void Descend(JsonPathSegment segment, JsonPathNode node, List<JsonPathNode> output) {
        Step();
        Select(segment, node, output);
        if (node.Value.Kind == JsonDataKind.Array) {
            for (int i = 0; i < node.Value.Items.Count; i++) Descend(segment, Item(node, i), output);
        } else if (node.Value.Kind == JsonDataKind.Object) {
            for (int i = 0; i < node.Value.Properties.Count; i++) Descend(segment, Member(node, i), output);
        }
    }

    private static JsonPathNode Item(JsonPathNode node, int index) => new JsonPathNode(node.Value.Items[index], JsonPointerPath.Child(node.Location, index));

    private static JsonPathNode Member(JsonPathNode node, int position) {
        KeyValuePair<string, JsonData> property = node.Value.Properties[position];
        return new JsonPathNode(property.Value, JsonPointerPath.Child(node.Location, property.Key));
    }

    private void Select(JsonPathSegment segment, JsonPathNode node, List<JsonPathNode> output) {
        foreach (JsonPathSelector selector in segment.Selectors) {
            Step();
            switch (selector.Kind) {
                case JsonPathSelectorKind.Name:
                    if (node.Value.Kind == JsonDataKind.Object && node.Value.TryGetProperty(selector.Name!, out JsonData member)) {
                        output.Add(new JsonPathNode(member, JsonPointerPath.Child(node.Location, selector.Name!)));
                    }
                    break;
                case JsonPathSelectorKind.Index:
                    if (node.Value.Kind != JsonDataKind.Array) break;
                    long index = selector.Index < 0 ? selector.Index + node.Value.Items.Count : selector.Index;
                    if (index >= 0 && index < node.Value.Items.Count) output.Add(Item(node, (int)index));
                    break;
                case JsonPathSelectorKind.Slice:
                    if (node.Value.Kind == JsonDataKind.Array) Slice(selector, node, output);
                    break;
                default:
                    int count = node.Value.Kind == JsonDataKind.Array ? node.Value.Items.Count : node.Value.Properties.Count;
                    for (int i = 0; i < count; i++) {
                        Step();
                        JsonPathNode child = node.Value.Kind == JsonDataKind.Array ? Item(node, i) : Member(node, i);
                        if (selector.Filter is null || Test(selector.Filter, child)) output.Add(child);
                    }
                    break;
            }
        }
    }

    /// <summary>The slice rules of RFC 9535 section 2.3.4.2.2.</summary>
    private void Slice(JsonPathSelector selector, JsonPathNode node, List<JsonPathNode> output) {
        long length = node.Value.Items.Count, step = selector.Step;
        if (step == 0) return;
        long start = Normalize(selector.Start ?? (step > 0 ? 0 : length - 1), length);
        long end = selector.End is { } written ? Normalize(written, length) : step > 0 ? length : -1;
        if (step > 0) {
            end = Clamp(end, 0, length);
            for (long i = Clamp(start, 0, length); i < end; i += step) {
                Step();
                output.Add(Item(node, (int)i));
            }
        } else {
            end = Clamp(end, -1, length - 1);
            for (long i = Clamp(start, -1, length - 1); i > end; i += step) {
                Step();
                output.Add(Item(node, (int)i));
            }
        }
    }

    private static long Normalize(long index, long length) => index >= 0 ? index : length + index;

    private static long Clamp(long value, long low, long high) => Math.Min(Math.Max(value, low), high);

    // ------------------------------------------------------------------ filters

    private bool Test(JsonPathExpression expression, JsonPathNode current) {
        Step();
        switch (expression.Kind) {
            case JsonPathExpressionKind.Or:
                foreach (JsonPathExpression operand in expression.Operands) {
                    if (Test(operand, current)) return true;
                }
                return false;
            case JsonPathExpressionKind.And:
                foreach (JsonPathExpression operand in expression.Operands) {
                    if (!Test(operand, current)) return false;
                }
                return true;
            case JsonPathExpressionKind.Not:
                return !Test(expression.Operands[0], current);
            case JsonPathExpressionKind.Compare:
                return Compare(expression.Comparison, Evaluate(expression.Operands[0], current), Evaluate(expression.Operands[1], current));
            case JsonPathExpressionKind.Query:
                return Nodes(expression.Query!, current).Count > 0;
            default:
                return Matches(expression, current);
        }
    }

    private List<JsonPathNode> Nodes(JsonPathQuery query, JsonPathNode current) =>
        Run(query, query.Relative ? new JsonPathNode(current.Value, null) : new JsonPathNode(_root, null));

    /// <summary>Gets one value, or null for "nothing": a query that selected nothing, or a function without a result.</summary>
    private JsonData? Evaluate(JsonPathExpression expression, JsonPathNode current) {
        if (expression.Kind == JsonPathExpressionKind.Literal) return expression.Literal;
        if (expression.Kind == JsonPathExpressionKind.Query) return Single(expression.Query!, current);
        if (expression.Function == JsonPathFunction.Count) return JsonData.CreateNumber((long)Nodes(expression.Operands[0].Query!, current).Count);
        if (expression.Function == JsonPathFunction.Value) return Single(expression.Operands[0].Query!, current);
        JsonData? value = Evaluate(expression.Operands[0], current);
        switch (value?.Kind) {
            case JsonDataKind.Array: return JsonData.CreateNumber((long)value.Items.Count);
            case JsonDataKind.Object: return JsonData.CreateNumber((long)value.Properties.Count);
            case JsonDataKind.String: return JsonData.CreateNumber((long)CodePoints(value.GetString()));
            default: return null;
        }
    }

    private JsonData? Single(JsonPathQuery query, JsonPathNode current) {
        List<JsonPathNode> nodes = Nodes(query, current);
        return nodes.Count == 1 ? nodes[0].Value : null;
    }

    private int CodePoints(string text) {
        Step(text.Length / 64);
        int count = text.Length;
        for (int i = 1; i < text.Length; i++) {
            if (char.IsLowSurrogate(text[i]) && char.IsHighSurrogate(text[i - 1])) count--;
        }
        return count;
    }

    private bool Matches(JsonPathExpression expression, JsonPathNode current) {
        if (Evaluate(expression.Operands[0], current) is not { Kind: JsonDataKind.String } text) return false;
        Regex? pattern = expression.Pattern;
        if (pattern is null) {
            if (Evaluate(expression.Operands[1], current) is not { Kind: JsonDataKind.String } written) return false;
            bool whole = expression.Function == JsonPathFunction.Match;
            string key = (whole ? "m" : "s") + written.GetString();
            _patterns ??= new Dictionary<string, Regex?>(StringComparer.Ordinal);
            if (!_patterns.TryGetValue(key, out pattern)) _patterns.Add(key, pattern = JsonPathRegex.TryCreate(written.GetString(), whole));
            if (pattern is null) return false;
        }
        try {
            Step(text.GetString().Length / 64);
            return pattern.IsMatch(text.GetString());
        } catch (RegexMatchTimeoutException exception) {
            throw new InvalidOperationException("A regular expression in the query took more than a second on one value.", exception);
        }
    }

    private bool Compare(JsonPathComparison comparison, JsonData? left, JsonData? right) {
        switch (comparison) {
            case JsonPathComparison.Equal: return JsonData.DeepEquals(left, right, _charge);
            case JsonPathComparison.NotEqual: return !JsonData.DeepEquals(left, right, _charge);
            case JsonPathComparison.Less: return IsLess(left, right);
            case JsonPathComparison.LessOrEqual: return IsLess(left, right) || JsonData.DeepEquals(left, right, _charge);
            case JsonPathComparison.Greater: return IsLess(right, left);
            default: return IsLess(right, left) || JsonData.DeepEquals(left, right, _charge);
        }
    }

    /// <summary>Only two numbers or two strings have an order; strings compare by code point.</summary>
    private bool IsLess(JsonData? left, JsonData? right) {
        if (left is null || right is null || left.Kind != right.Kind) return false;
        Step(JsonData.CompareCost(left, right));
        if (left.Kind == JsonDataKind.Number) return JsonData.CompareNumbers(left, right) < 0;
        return left.Kind == JsonDataKind.String && CompareCodePoints(left.GetString(), right.GetString()) < 0;
    }

    private static int CompareCodePoints(string left, string right) {
        int length = Math.Min(left.Length, right.Length);
        for (int i = 0; i < length; i++) {
            char a = left[i], b = right[i];
            if (a == b) continue;
            // In UTF-16 the halves of a pair sort before U+E000 to U+FFFF, although their character comes after.
            bool pairA = char.IsSurrogate(a), pairB = char.IsSurrogate(b);
            return pairA == pairB ? a.CompareTo(b) : pairA ? 1 : -1;
        }
        return left.Length.CompareTo(right.Length);
    }
}
