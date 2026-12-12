namespace OfficeIMO.Access {
    // The column owns identity. A calculated result can have its own name and type.
    internal sealed class AccessRecordProjection {
        private readonly Dictionary<AccessColumn, (string Name, AccessDataType Type)> _outputs = new();
        private readonly Dictionary<string, AccessColumn> _fields = new(StringComparer.OrdinalIgnoreCase);

        internal AccessRecordProjection(IEnumerable<AccessColumn> fields, Func<AccessColumn, string?>? alias = null,
            Func<AccessColumn, AccessDataType>? type = null) {
            Columns = fields.ToArray();
            foreach (var column in Columns) {
                var name = alias?.Invoke(column) ?? column.Name;
                _outputs.Add(column, (name, type?.Invoke(column) ?? column.DataType));
                _fields.Add(name, column);
            }
        }

        internal static readonly AccessRecordProjection Empty = new(Array.Empty<AccessColumn>());
        internal IReadOnlyList<AccessColumn> Columns { get; }
        internal AccessColumn? Find(string name) => _fields.TryGetValue(name, out var field) ? field : null;
        internal bool Contains(AccessColumn field) => _outputs.ContainsKey(field);
        internal string OutputName(AccessColumn field) => Output(field).Name;
        internal AccessDataType OutputType(AccessColumn field) => Output(field).Type;
        private (string Name, AccessDataType Type) Output(AccessColumn field) =>
            _outputs.TryGetValue(field, out var value) ? value :
            throw new ArgumentException($"The record source does not project [{field.Name}].", nameof(field));

        internal bool Matches(AccessRecordProjection other) => Columns.SequenceEqual(other.Columns) &&
            Columns.All(c => Output(c) == other.Output(c));
    }
}
