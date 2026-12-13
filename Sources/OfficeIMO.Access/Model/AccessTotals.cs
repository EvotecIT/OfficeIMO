namespace OfficeIMO.Access {
    /// <summary>A grouped SELECT over one local table. Results are supplied by the caller.</summary>
    public sealed class AccessTotals : AccessQuery {
        internal enum Aggregate { Sum, Count, Min, Max }

        internal readonly AccessColumn Key;
        internal readonly (AccessColumn Field, string Alias, Aggregate Function)[] Measures;
        private AccessTotals(AccessColumn key, (AccessColumn Field, string Alias, Aggregate Function)[] measures) {
            Key = key;
            Measures = measures;
        }

        /// <summary>Starts a totals query grouped by an integer, Short Text or Date/Time field.</summary>
        public static AccessTotals GroupBy(AccessColumn field) {
            if (field == null) throw new ArgumentNullException(nameof(field));
            field.EnsureAttached();
            if (field.DataType is not (AccessDataType.Int32 or AccessDataType.AutoNumber or AccessDataType.ShortText or AccessDataType.DateTime))
                throw new ArgumentException("Choose an Int32, AutoNumber, Short Text or Date/Time key.", nameof(field));
            return new AccessTotals(field, Array.Empty<(AccessColumn, string, Aggregate)>());
        }

        /// <summary>Projects the sum of non-null Currency values under the supplied output name.</summary>
        public AccessTotals Sum(AccessColumn field, string alias) => Add(field, alias, Aggregate.Sum);

        /// <summary>Projects the lowest non-null Currency amount, or Null for an unpriced group.</summary>
        public AccessTotals Min(AccessColumn field, string alias) => Add(field, alias, Aggregate.Min);

        /// <summary>Projects the highest non-null Currency amount, or Null for an unpriced group.</summary>
        public AccessTotals Max(AccessColumn field, string alias) => Add(field, alias, Aggregate.Max);

        /// <summary>Projects the number of non-null values as an Int32.</summary>
        public AccessTotals Count(AccessColumn field, string alias) => Add(field, alias, Aggregate.Count);

        internal AccessTotals Add(AccessColumn field, string alias, Aggregate function) {
            if (field == null) throw new ArgumentNullException(nameof(field));
            if (Measures.Length >= 254) throw new InvalidOperationException("Access allows at most 255 output fields.");
            Check(field, alias, function);
            if (Shadows(Key.Table, alias)) throw new ArgumentException("Choose a unique output name.", nameof(alias));
            return new AccessTotals(Key, Measures.Concat(new[] { (field, alias, function) }).ToArray());
        }

        private void Check(AccessColumn field, string alias, Aggregate function) {
            field.EnsureAttached();
            if (field.Table != Key.Table) throw new ArgumentException("Choose fields from the grouped table.", nameof(field));
            if (function != Aggregate.Count ? field.DataType != AccessDataType.Currency :
                field.DataType is not (AccessDataType.Currency or AccessDataType.Int32 or AccessDataType.AutoNumber or AccessDataType.ShortText or AccessDataType.DateTime))
                throw new ArgumentException("Unsupported totals field type.", nameof(field));
            AccessNativeWriter.ValidateName(AccessNamedObject.ValidateName(alias));
            if (Key.Table.Columns.Any(c => string.Equals(c.Name, alias, StringComparison.OrdinalIgnoreCase)))
                throw new ArgumentException("Choose an output name distinct from source fields.", nameof(alias));
        }

        internal override void Validate(AccessDocument document) {
            Key.EnsureAttached();
            if (Measures.Length == 0) throw new ArgumentException("Add at least one aggregate output.");
            if (!document.Tables.Contains(Key.Table) || Key.Table.IsLinked || Key.Table.IsSystem)
                throw new ArgumentException("Choose a local table in this document.");
            AccessNativeWriter.ValidateName(Key.Table.Name);
            AccessNativeWriter.ValidateName(Key.Name);
            foreach (var measure in Measures) {
                Check(measure.Field, measure.Alias, measure.Function);
                AccessNativeWriter.ValidateName(measure.Field.Name);
            }
        }

        internal override bool References(AccessTable table) => Key.Table == table;
        internal override bool References(AccessColumn field) => field == Key || Measures.Any(m => m.Field == field);
        internal override bool Shadows(AccessTable table, string name) =>
            References(table) && Measures.Any(m => string.Equals(m.Alias, name, StringComparison.OrdinalIgnoreCase));
        internal static string Expression(AccessColumn field, Aggregate function) =>
            $"{function}({AccessJoin.Field(field)})";
        internal override string Sql => $"SELECT {AccessJoin.Field(Key)}, " +
            string.Join(", ", Measures.Select(m => $"{Expression(m.Field, m.Function)} AS [{m.Alias}]")) +
            $"\nFROM [{Key.Table.Name}]\nGROUP BY {AccessJoin.Field(Key)};";

        internal AccessRecordProjection Projection() => new AccessRecordProjection(
            new[] { new AccessRecordProjection.Output(Key, Key.Name, Key.DataType) }.Concat(
                Measures.Select(m => new AccessRecordProjection.Output(m.Field, m.Alias,
                    m.Function == Aggregate.Count ? AccessDataType.Int32 : AccessDataType.Currency))));
    }
}
