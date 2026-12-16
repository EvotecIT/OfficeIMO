namespace OfficeIMO.Excel {
    /// <summary>
    /// Keeps the custom properties of a workbook, keyed by trimmed, case-insensitive name. They are written when the workbook saves.
    /// </summary>
    internal sealed class ExcelCustomPropertyStore : IOfficeCustomPropertyStore {
        private readonly Dictionary<string, ExcelCustomPropertyEntry> _properties = new(StringComparer.OrdinalIgnoreCase);
        private readonly ExcelDocument _document;

        internal ExcelCustomPropertyStore(ExcelDocument document) => _document = document;

        /// <summary>Replaces the properties with the ones read from the package, without reporting a change.</summary>
        internal void ReplaceWith(IEnumerable<KeyValuePair<string, ExcelCustomPropertyEntry>> properties) {
            _properties.Clear();
            foreach (KeyValuePair<string, ExcelCustomPropertyEntry> property in properties) {
                _properties[NormalizeKey(property.Key)] = property.Value;
            }
        }

        internal IEnumerable<string> Keys => _properties.Keys;

        internal IEnumerable<KeyValuePair<string, ExcelCustomPropertyEntry>> Entries => _properties;

        public int Count => _properties.Count;

        public bool TryGetValue(string name, out OfficeCustomProperty? value) {
            if (_properties.TryGetValue(NormalizeLookup(name), out ExcelCustomPropertyEntry? entry)) {
                value = entry.Property;
                return true;
            }

            value = null;
            return false;
        }

        internal bool ContainsKey(string name) => _properties.ContainsKey(NormalizeLookup(name));

        public void Set(string name, OfficeCustomProperty value) {
            ArgumentNullException.ThrowIfNull(value);
            _properties[NormalizeKey(name)] = new ExcelCustomPropertyEntry(value);
            _document.MarkCustomDocumentPropertiesChanged();
        }

        public bool Remove(string name) {
            if (string.IsNullOrWhiteSpace(name) || !_properties.Remove(name.Trim())) return false;
            _document.MarkCustomDocumentPropertiesChanged();
            return true;
        }

        public IReadOnlyList<KeyValuePair<string, OfficeCustomProperty>> Snapshot() =>
            _properties.Select(pair => new KeyValuePair<string, OfficeCustomProperty>(pair.Key, pair.Value.Property)).ToList();

        private static string NormalizeKey(string key) {
            ArgumentException.ThrowIfNullOrWhiteSpace(key);
            return key.Trim();
        }

        private static string NormalizeLookup(string key) {
            ArgumentNullException.ThrowIfNull(key);
            return key.Trim();
        }
    }
}
