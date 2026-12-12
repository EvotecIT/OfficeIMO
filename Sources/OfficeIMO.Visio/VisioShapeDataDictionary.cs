namespace OfficeIMO.Visio;

// The public Data indexer can replace a native null with the same empty
// cache. Initial population precedes the corresponding typed row.
internal sealed class VisioShapeDataDictionary : Dictionary<string, string>, IDictionary<string, string> {
    private readonly IList<VisioShapeDataRow> _rows;

    internal VisioShapeDataDictionary(IList<VisioShapeDataRow> rows) => _rows = rows;

    string IDictionary<string, string>.this[string key] {
        get => this[key];
        set {
            if (ContainsKey(key)) {
                foreach (var row in _rows)
                    if (row.Name == key) row.MarkValueAssigned();
            }
            this[key] = value;
        }
    }
}
