using System.Collections;
using System.Text.Json;

namespace OfficeIMO.Adf;

/// <summary>
/// The attributes or unknown properties of one ADF object, in source order. Parsed properties stay in an array of the
/// exact size until the first change moves them to a dictionary.
/// </summary>
internal sealed class AdfJsonProperties : IReadOnlyDictionary<string, JsonElement> {
    internal static readonly AdfJsonProperties Empty = new(Array.Empty<KeyValuePair<string, JsonElement>>(), null);

    /// <summary>Up to this many parsed properties are compared one by one; more need an index.</summary>
    internal const int MaxUnindexedCount = 8;

    private KeyValuePair<string, JsonElement>[] _parsed;
    private Dictionary<string, int>? _parsedPositions;
    private Dictionary<string, JsonElement>? _changed;

    internal AdfJsonProperties() : this(Array.Empty<KeyValuePair<string, JsonElement>>(), null) { }

    internal AdfJsonProperties(KeyValuePair<string, JsonElement>[] parsed, Dictionary<string, int>? parsedPositions) {
        _parsed = parsed;
        _parsedPositions = parsedPositions;
    }

    public int Count => _changed?.Count ?? _parsed.Length;
    public IEnumerable<string> Keys => _changed?.Keys ?? _parsed.Select(static item => item.Key);
    public IEnumerable<JsonElement> Values => _changed?.Values ?? _parsed.Select(static item => item.Value);
    public JsonElement this[string key] => TryGetValue(key, out JsonElement value) ? value : throw new KeyNotFoundException();
    public bool ContainsKey(string key) => TryGetValue(key, out _);

    public bool TryGetValue(string key, out JsonElement value) {
        if (_changed != null) return _changed.TryGetValue(key, out value);
        ArgumentNullException.ThrowIfNull(key);
        if (_parsedPositions != null) {
            bool found = _parsedPositions.TryGetValue(key, out int position);
            value = found ? _parsed[position].Value : default;
            return found;
        }
        foreach (KeyValuePair<string, JsonElement> item in _parsed) {
            if (string.Equals(item.Key, key, StringComparison.Ordinal)) {
                value = item.Value;
                return true;
            }
        }
        value = default;
        return false;
    }

    internal void Set(string name, JsonElement value) => Changed()[name] = value;

    internal bool Remove(string name) => Changed().Remove(name);

    private Dictionary<string, JsonElement> Changed() {
        if (_changed == null) {
            var changed = new Dictionary<string, JsonElement>(StringComparer.Ordinal);
            foreach (KeyValuePair<string, JsonElement> item in _parsed) changed.Add(item.Key, item.Value);
            _changed = changed;
            _parsed = Array.Empty<KeyValuePair<string, JsonElement>>();
            _parsedPositions = null;
        }
        return _changed;
    }

    public Enumerator GetEnumerator() => new(this);
    IEnumerator<KeyValuePair<string, JsonElement>> IEnumerable<KeyValuePair<string, JsonElement>>.GetEnumerator() =>
        _changed?.GetEnumerator() ?? ((IEnumerable<KeyValuePair<string, JsonElement>>)_parsed).GetEnumerator();
    IEnumerator IEnumerable.GetEnumerator() => ((IEnumerable<KeyValuePair<string, JsonElement>>)this).GetEnumerator();

    internal struct Enumerator {
        private readonly KeyValuePair<string, JsonElement>[]? _parsed;
        private Dictionary<string, JsonElement>.Enumerator _changed;
        private int _index;

        internal Enumerator(AdfJsonProperties properties) {
            _index = -1;
            if (properties._changed != null) {
                _parsed = null;
                _changed = properties._changed.GetEnumerator();
            } else {
                _parsed = properties._parsed;
                _changed = default;
            }
        }

        public readonly KeyValuePair<string, JsonElement> Current => _parsed != null ? _parsed[_index] : _changed.Current;

        public bool MoveNext() => _parsed != null ? ++_index < _parsed.Length : _changed.MoveNext();
    }
}
