namespace OfficeIMO.Browser;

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

    /// <summary>Names of the fields another format would lose, without ids, icons and empty values.</summary>
    internal IEnumerable<string> Meaningful =>
        _values.Where(value => !Housekeeping.Contains(value.Key) && !IsEmpty(value.Value)).Select(value => value.Key);

    private static bool IsEmpty(JsonData value) => value.Kind switch {
        JsonDataKind.Null => true,
        JsonDataKind.Boolean => !value.GetBoolean(),
        JsonDataKind.Number => value.TryGetDecimal(out decimal number) && number == 0,
        JsonDataKind.String => value.GetString() is "" or "0",
        JsonDataKind.Array => value.Items.All(IsEmpty),
        _ => value.Properties.All(property => IsEmpty(property.Value))
    };
}
