namespace OfficeIMO.Access {
    // Keep column identities until serialization so a model rename updates every sort key.
    internal sealed class AccessQueryOrder {
        internal readonly struct Key {
            internal Key(AccessColumn field, bool descending, bool projected, int? ordinal, string? alias = null) {
                Field = field;
                Descending = descending;
                _projected = projected;
                _alias = alias;
                _ordinal = ordinal;
            }
            private readonly bool _projected;
            private readonly string? _alias;
            private readonly int? _ordinal;
            internal AccessColumn Field { get; }
            internal bool Descending { get; }
            internal string Expression => _ordinal?.ToString(System.Globalization.CultureInfo.InvariantCulture) ??
                (_projected ? $"[{_alias ?? Field.Name}]" : $"[{Field.Table.Name}].[{Field.Name}]");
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
            return Add(new Key(field, descending, projected, null, projected ? source.Alias(field) : null), append);
        }

        internal static void ValidateType(AccessColumn field) {
            if (field.DataType is not (AccessDataType.AutoNumber or AccessDataType.Byte or AccessDataType.Int16 or
                AccessDataType.Int32 or AccessDataType.Single or AccessDataType.Double or AccessDataType.Decimal or
                AccessDataType.Currency or AccessDataType.DateTime or AccessDataType.Boolean or AccessDataType.Guid or
                AccessDataType.ShortText))
                throw new NotSupportedException("The field type is unsupported for saved query ordering.");
        }

        internal AccessQueryOrder AddField(AccessColumn field, bool descending, bool append) {
            ValidateType(field);
            return Add(new Key(field, descending, false, null), append);
        }

        internal AccessQueryOrder AddOrdinal(AccessSelect source, int ordinal, bool descending, bool append) {
            if (ordinal < 1 || ordinal > source.Columns.Length) throw new ArgumentOutOfRangeException(nameof(ordinal));
            var field = source.Columns[ordinal - 1];
            source.CheckSort(field);
            return Add(new Key(field, descending, true, ordinal), append);
        }

        private AccessQueryOrder Add(Key key, bool append) {
            if (!append) return new AccessQueryOrder(new[] { key });
            if (Keys.Count == 0) throw new InvalidOperationException("Set the first sort field with OrderBy.");
            if (Keys.Any(k => k.Field == key.Field)) throw new ArgumentException("Sort fields must be distinct.");
            return new AccessQueryOrder(Keys.Concat(new[] { key }).ToArray());
        }
    }
}
