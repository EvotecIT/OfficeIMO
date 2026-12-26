namespace OfficeIMO.BrowserData;

internal enum NativeFormat { Chromium, Firefox, Html }

/// <summary>Source fields without a place in the model. Never changed, so copies share them.</summary>
internal sealed class NativeFields {
    // Page icons come back when a page is opened again, and ids mean nothing outside the file they came from.
    private static readonly HashSet<string> Housekeeping = new(StringComparer.OrdinalIgnoreCase) {
        "id", "guid", "index", "root", "show_icon", "source", "sync_transaction_version", "iconUri", "charset",
        "ICON", "ICON_URI", "LAST_CHARSET", "FOLDED"
    };

    private readonly List<KeyValuePair<string, JsonData>> _values;

    private NativeFields(NativeFormat format, List<KeyValuePair<string, JsonData>> values) => (Format, _values) = (format, values);

    internal NativeFormat Format { get; }

    internal IReadOnlyList<KeyValuePair<string, JsonData>> Values => _values;

    internal static NativeFields? From(NativeFormat format, IEnumerable<KeyValuePair<string, JsonData>> values) {
        List<KeyValuePair<string, JsonData>> kept = values.ToList();
        return kept.Count == 0 ? null : new NativeFields(format, kept);
    }

    internal JsonData? Find(string name) {
        foreach (KeyValuePair<string, JsonData> value in _values)
            if (value.Key == name) return value.Value;
        return null;
    }

    // Counters every bookmark of the browser has, where zero means "never".
    private static readonly HashSet<string> Counters = new(StringComparer.Ordinal) { "date_last_used", "visit_count" };

    /// <summary>Names of the fields another format would lose, without ids, icons and fields that say nothing.</summary>
    internal IEnumerable<string> Meaningful =>
        _values.Where(value => !Housekeeping.Contains(value.Key) && !IsEmpty(value.Value) && !(Counters.Contains(value.Key) && IsZero(value.Value))).Select(value => value.Key);

    /// <summary>The meaningful fields a browser doesn't write to its top folders by itself.</summary>
    internal IEnumerable<string> SetOnTopFolder => Meaningful.Where(static name => !Counters.Contains(name));

    private static bool IsZero(JsonData value) =>
        value.Kind == JsonDataKind.String ? value.GetString() == "0" : value.Kind == JsonDataKind.Number && value.TryGetDecimal(out decimal number) && number == 0;

    // A zero or false in a field this library doesn't know can mean something.
    private static bool IsEmpty(JsonData value) => value.Kind switch {
        JsonDataKind.Null => true,
        JsonDataKind.Boolean or JsonDataKind.Number => false,
        JsonDataKind.String => value.GetString().Length == 0,
        JsonDataKind.Array => value.Items.All(IsEmpty),
        _ => value.Properties.All(property => IsEmpty(property.Value))
    };
}
