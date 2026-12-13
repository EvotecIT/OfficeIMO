namespace OfficeIMO.Access {
    // Output names identify result fields. Several aggregates can share a source column.
    internal sealed class AccessRecordProjection {
        internal readonly record struct Output(AccessColumn Column, string Name, AccessDataType Type);
        private readonly Dictionary<string, Output> _names = new(StringComparer.OrdinalIgnoreCase);
        private readonly Dictionary<AccessColumn, Output?> _columns = new();

        internal AccessRecordProjection(IEnumerable<AccessColumn> fields, Func<AccessColumn, string?>? alias = null,
            Func<AccessColumn, AccessDataType>? type = null)
            : this(fields.Select(c => new Output(c, alias?.Invoke(c) ?? c.Name, type?.Invoke(c) ?? c.DataType))) { }

        internal AccessRecordProjection(IEnumerable<Output> outputs) {
            Outputs = outputs.ToArray();
            foreach (var output in Outputs) {
                _names.Add(output.Name, output);
                _columns[output.Column] = _columns.ContainsKey(output.Column) ? null : output;
            }
        }

        internal static readonly AccessRecordProjection Empty = new(Array.Empty<AccessColumn>());
        internal IReadOnlyList<Output> Outputs { get; }
        internal AccessColumn? Find(string name) => _names.TryGetValue(name, out var output) ? output.Column : null;
        internal bool Contains(AccessColumn field) => _columns.ContainsKey(field);
        internal bool IsAmbiguous(AccessColumn field) => _columns.TryGetValue(field, out var output) && !output.HasValue;
        internal Output Resolve(string name) => _names.TryGetValue(name, out var output) ? output :
            throw new ArgumentException($"The record source does not project [{name}].", nameof(name));
        internal string OutputName(AccessColumn field) => Resolve(field).Name;
        internal AccessDataType OutputType(AccessColumn field) => Resolve(field).Type;
        private Output Resolve(AccessColumn field) {
            if (!_columns.TryGetValue(field, out var output))
                throw new ArgumentException($"The record source does not project [{field.Name}].", nameof(field));
            return output ?? throw new ArgumentException($"[{field.Name}] has multiple outputs. Bind the text box by output name.", nameof(field));
        }

        internal bool Matches(AccessRecordProjection other) => Outputs.SequenceEqual(other.Outputs);
    }
}
