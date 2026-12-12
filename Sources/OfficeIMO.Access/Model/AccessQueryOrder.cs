namespace OfficeIMO.Access {
    // Keep column identities until serialization so a model rename updates every sort key.
    internal sealed class AccessQueryOrder {
        internal readonly struct Key {
            internal Key(AccessColumn field, bool descending, bool projected) {
                Field = field;
                Descending = descending;
                _projected = projected;
            }
            private readonly bool _projected;
            internal AccessColumn Field { get; }
            internal bool Descending { get; }
            internal string Expression => _projected ? $"[{Field.Name}]" : $"[{Field.Table.Name}].[{Field.Name}]";
        }

        internal static readonly AccessQueryOrder Empty = new AccessQueryOrder(Array.Empty<Key>());
        private AccessQueryOrder(Key[] keys) => Keys = Array.AsReadOnly(keys);
        internal IReadOnlyList<Key> Keys { get; }
        internal string Sql => Keys.Count == 0 ? "" : "\nORDER BY " +
            string.Join(", ", Keys.Select(k => k.Expression + (k.Descending ? " DESC" : "")));

        internal AccessQueryOrder Add(AccessSelect source, AccessColumn field, bool descending, bool projected, bool append) {
            source.CheckSort(field);
            if (projected && !source.Columns.Contains(field))
                throw new ArgumentException("Choose a projected field from the first UNION branch.", nameof(field));
            var key = new Key(field, descending, projected);
            if (!append) return new AccessQueryOrder(new[] { key });
            if (Keys.Count == 0) throw new InvalidOperationException("Set the first sort field with OrderBy.");
            if (Keys.Any(k => k.Field == field)) throw new ArgumentException("Sort fields must be distinct.", nameof(field));
            return new AccessQueryOrder(Keys.Concat(new[] { key }).ToArray());
        }
    }
}
