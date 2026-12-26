using System.Globalization;
using System.Runtime.CompilerServices;
using System.Text.RegularExpressions;

namespace OfficeIMO.Json;

/// <summary>
/// Runs a query on one document. Each value goes through the remaining segments before the next one, which gives the
/// order of RFC 9535 without lists between the segments, and only selected values get their location built.
/// </summary>
internal sealed class JsonPathEvaluation {
    private const long MaxSteps = 10_000_000;
    private readonly JsonData _root;
    private readonly CancellationToken _cancellationToken;
    private Dictionary<string, Regex?>? _patterns;
    private readonly Action<long> _charge;
    private long _steps;
    private int _filters;
    // The way from the document to the value a selection is at.
    private Place[] _places = new Place[8];

    /// <summary>One step down the document, with its location once a selected value below it needed one.</summary>
    private struct Place {
        public string? Name;
        public int Index;
        public JsonPointerPath? Path;
    }

    /// <summary>What a run of a query is for: listing the matches, or only as many as a filter has to know about.</summary>
    private sealed class Selection {
        public readonly List<JsonPathSegment> Segments;
        public readonly JsonPathSelector[] FixedEnd;
        public readonly List<JsonPathMatch>? Matches;
        private readonly int _enough;
        public int Count;
        public JsonData? Last;

        public Selection(JsonPathQuery query, List<JsonPathMatch>? matches, int enough) {
            Segments = query.Segments;
            FixedEnd = query.FixedEnd;
            Matches = matches;
            _enough = enough;
        }

        public bool Complete => Count >= _enough;
    }

    public JsonPathEvaluation(JsonData root, CancellationToken cancellationToken) {
        _root = root;
        _cancellationToken = cancellationToken;
        _charge = Step;
        cancellationToken.ThrowIfCancellationRequested();
    }

    public List<JsonPathMatch> Run(JsonPathQuery query) {
        var matches = new List<JsonPathMatch>();
        try {
            Continue(new Selection(query, matches, int.MaxValue), 0, _root, 0);
        } catch (InsufficientExecutionStackException exception) {
            throw new InvalidOperationException("The query and the document nest too deep to run on this thread.", exception);
        }
        return matches;
    }

    /// <summary>Deep documents and filters inside filters multiply; the check costs too much to make for every value.</summary>
    private void CheckStack(int depth) {
        if (depth > 64 || _filters > 4) RuntimeHelpers.EnsureSufficientExecutionStack();
    }

    private void Step() => Step(1);

    private void Step(long count) {
        long before = _steps;
        _steps += count;
        if (_steps > MaxSteps) throw new InvalidOperationException("The query needs more than " + MaxSteps.ToString("N0", CultureInfo.InvariantCulture) + " steps on this document.");
        if (_steps >> 10 != before >> 10) _cancellationToken.ThrowIfCancellationRequested();
    }

    /// <summary>Applies the segments from <paramref name="segment"/> on to a value; returns false once the selection is complete.</summary>
    private bool Continue(Selection selection, int segment, JsonData value, int depth) {
        if (segment < selection.Segments.Count - selection.FixedEnd.Length) {
            CheckStack(depth);
            return selection.Segments[segment].Descendant ? Descend(selection, segment, value, depth) : Select(selection, segment, value, depth);
        }
        if (Follow(selection.FixedEnd, value) is not { } last) return true;
        selection.Count++;
        selection.Last = last;
        selection.Matches?.Add(new JsonPathMatch(last, Location(depth), selection.FixedEnd));
        return !selection.Complete;
    }

    /// <summary>Applies a segment to a value and everything below it, parents first. Data nests at most 1024 levels.</summary>
    private bool Descend(Selection selection, int segment, JsonData value, int depth) {
        Step();
        CheckStack(depth);
        if (!Select(selection, segment, value, depth)) return false;
        if (value.Kind == JsonDataKind.Array) {
            JsonData[] items = value.ItemArray;
            for (int i = 0; i < items.Length; i++) {
                if (selection.Matches is not null) Enter(depth, null, i);
                if (!Descend(selection, segment, items[i], depth + 1)) return false;
            }
        } else if (value.Kind == JsonDataKind.Object) {
            foreach (KeyValuePair<string, JsonData> property in value.PropertyArray) {
                if (selection.Matches is not null) Enter(depth, property.Key, -1);
                if (!Descend(selection, segment, property.Value, depth + 1)) return false;
            }
        }
        return true;
    }

    /// <summary>Goes on with an item or member of a value, when a filter selects it.</summary>
    private bool Take(Selection selection, int segment, JsonPathExpression? filter, JsonData value, string? name, int index, int depth) {
        if (filter is not null) {
            _filters++;
            bool selected = Test(filter, value);
            _filters--;
            if (!selected) return true;
        }
        if (selection.Matches is not null) Enter(depth, name, index);
        return Continue(selection, segment + 1, value, depth + 1);
    }

    private void Enter(int depth, string? name, int index) {
        if (depth == _places.Length) Array.Resize(ref _places, depth * 2);
        _places[depth] = new Place { Name = name, Index = index };
    }

    /// <summary>Builds the location of the current value, sharing the part that an earlier match below the same value built.</summary>
    private JsonPointerPath? Location(int depth) {
        int built = depth;
        while (built > 0 && _places[built - 1].Path is null) built--;
        JsonPointerPath? path = built == 0 ? null : _places[built - 1].Path;
        for (; built < depth; built++) {
            ref Place place = ref _places[built];
            place.Path = path = place.Name is { } name ? JsonPointerPath.Child(path, name) : JsonPointerPath.Child(path, place.Index);
        }
        return path;
    }

    private bool Select(Selection selection, int segment, JsonData value, int depth) {
        foreach (JsonPathSelector selector in selection.Segments[segment].Selectors) {
            Step();
            switch (selector.Kind) {
                case JsonPathSelectorKind.Name:
                case JsonPathSelectorKind.Index:
                    if (Child(selector, value, out int index) is { } child && !Take(selection, segment, null, child, selector.Name, index, depth)) return false;
                    break;
                case JsonPathSelectorKind.Slice:
                    if (value.Kind == JsonDataKind.Array && !Slice(selection, segment, selector, value.ItemArray, depth)) return false;
                    break;
                default:
                    if (value.Kind == JsonDataKind.Array) {
                        JsonData[] items = value.ItemArray;
                        for (int i = 0; i < items.Length; i++) {
                            Step();
                            if (!Take(selection, segment, selector.Filter, items[i], null, i, depth)) return false;
                        }
                    } else if (value.Kind == JsonDataKind.Object) {
                        foreach (KeyValuePair<string, JsonData> property in value.PropertyArray) {
                            Step();
                            if (!Take(selection, segment, selector.Filter, property.Value, property.Key, -1, depth)) return false;
                        }
                    }
                    break;
            }
        }
        return true;
    }

    /// <summary>Gets the value at the end of a way of names and indexes, or null.</summary>
    private JsonData? Follow(JsonPathSelector[] selectors, JsonData value) {
        JsonData? current = value;
        for (int i = 0; current is not null && i < selectors.Length; i++) {
            Step();
            current = Child(selectors[i], current, out _);
        }
        return current;
    }

    /// <summary>Gets the value a name or index selects, or null.</summary>
    private static JsonData? Child(JsonPathSelector selector, JsonData value, out int index) {
        index = -1;
        if (selector.Kind == JsonPathSelectorKind.Name) return value.Kind == JsonDataKind.Object && value.TryGetProperty(selector.Name!, out JsonData member) ? member : null;
        if (value.Kind != JsonDataKind.Array) return null;
        JsonData[] items = value.ItemArray;
        long position = selector.Index < 0 ? selector.Index + items.Length : selector.Index;
        if (position < 0 || position >= items.Length) return null;
        index = (int)position;
        return items[index];
    }

    /// <summary>The slice rules of RFC 9535 section 2.3.4.2.2.</summary>
    private bool Slice(Selection selection, int segment, JsonPathSelector selector, JsonData[] items, int depth) {
        long length = items.Length, step = selector.Step;
        if (step == 0) return true;
        long start = Normalize(selector.Start ?? (step > 0 ? 0 : length - 1), length);
        long end = selector.End is { } written ? Normalize(written, length) : step > 0 ? length : -1;
        start = step > 0 ? Clamp(start, 0, length) : Clamp(start, -1, length - 1);
        end = step > 0 ? Clamp(end, 0, length) : Clamp(end, -1, length - 1);
        for (long i = start; step > 0 ? i < end : i > end; i += step) {
            Step();
            if (!Take(selection, segment, null, items[(int)i], null, (int)i, depth)) return false;
        }
        return true;
    }

    private static long Normalize(long index, long length) => index >= 0 ? index : length + index;

    private static long Clamp(long value, long low, long high) => Math.Min(Math.Max(value, low), high);

    // ------------------------------------------------------------------ filters

    private bool Test(JsonPathExpression expression, JsonData current) {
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
                return expression.Query!.IsSingular ? Single(expression.Query, current) is not null : Select(expression.Query, current, enough: 1).Complete;
            default:
                return Matches(expression, current);
        }
    }

    /// <summary>Runs a query inside a filter until it has selected enough values.</summary>
    private Selection Select(JsonPathQuery query, JsonData current, int enough) {
        var selection = new Selection(query, null, enough);
        Continue(selection, 0, query.Relative ? current : _root, 0);
        return selection;
    }

    /// <summary>Gets one value, or null for "nothing": a query that selected nothing, or a function without a result.</summary>
    private JsonData? Evaluate(JsonPathExpression expression, JsonData current) {
        if (expression.Kind == JsonPathExpressionKind.Literal) return expression.Literal;
        if (expression.Kind == JsonPathExpressionKind.Query) return Single(expression.Query!, current);
        if (expression.Function == JsonPathFunction.Count) return JsonData.CreateNumber((long)Select(expression.Operands[0].Query!, current, int.MaxValue).Count);
        if (expression.Function == JsonPathFunction.Value) return Single(expression.Operands[0].Query!, current);
        JsonData? value = Evaluate(expression.Operands[0], current);
        switch (value?.Kind) {
            case JsonDataKind.Array: return JsonData.CreateNumber((long)value.Items.Count);
            case JsonDataKind.Object: return JsonData.CreateNumber((long)value.Properties.Count);
            case JsonDataKind.String: return JsonData.CreateNumber((long)CodePoints(value.GetString()));
            default: return null;
        }
    }

    private JsonData? Single(JsonPathQuery query, JsonData current) {
        if (query.IsSingular) {
            JsonData? value = query.Relative ? current : _root;
            for (int i = 0; value is not null && i < query.Segments.Count - query.FixedEnd.Length; i++) {
                Step();
                value = Child(query.Segments[i].Single!, value, out _);
            }
            return value is null ? null : Follow(query.FixedEnd, value);
        }
        Selection selection = Select(query, current, enough: 2);
        return selection.Count == 1 ? selection.Last : null;
    }

    private int CodePoints(string text) {
        Step(text.Length / 64);
        int count = text.Length;
        for (int i = 1; i < text.Length; i++) {
            if (char.IsLowSurrogate(text[i]) && char.IsHighSurrogate(text[i - 1])) count--;
        }
        return count;
    }

    private bool Matches(JsonPathExpression expression, JsonData current) {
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
