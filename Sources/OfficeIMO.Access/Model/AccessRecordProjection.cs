namespace OfficeIMO.Access {
    // A result name belongs to the saved projection. Its source column still
    // owns identity and type, even for a type-preserving calculation supplied by a caller.
    internal sealed class AccessRecordProjection {
        private readonly Dictionary<AccessColumn, string> _names = new();
        private readonly Dictionary<string, AccessColumn> _fields = new(StringComparer.OrdinalIgnoreCase);

        internal AccessRecordProjection(IEnumerable<AccessColumn> fields, Func<AccessColumn, string?>? alias = null) {
            Columns = fields.ToArray();
            foreach (var column in Columns) {
                var name = alias?.Invoke(column) ?? column.Name;
                _names.Add(column, name);
                _fields.Add(name, column);
            }
        }

        internal static readonly AccessRecordProjection Empty = new(Array.Empty<AccessColumn>());
        internal IReadOnlyList<AccessColumn> Columns { get; }
        internal AccessColumn? Find(string name) => _fields.TryGetValue(name, out var field) ? field : null;
        internal bool Contains(AccessColumn field) => _names.ContainsKey(field);
        internal string OutputName(AccessColumn field) => _names.TryGetValue(field, out var name) ? name :
            throw new ArgumentException($"The record source does not project [{field.Name}].", nameof(field));

        internal bool Matches(AccessRecordProjection other) => Columns.SequenceEqual(other.Columns) &&
            Columns.All(c => OutputName(c) == other.OutputName(c));
    }
}
