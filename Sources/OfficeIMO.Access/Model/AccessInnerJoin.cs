namespace OfficeIMO.Access {
    /// <summary>A saved equality join between two local tables. The document never executes the query.</summary>
    public sealed class AccessInnerJoin : AccessQuery {
        internal AccessColumn Left { get; }
        internal AccessColumn Right { get; }
        internal AccessColumn[] Columns { get; }
        private readonly Dictionary<AccessColumn, string> _aliases;

        /// <summary>Projects distinct fields from either table in order. Both keys must be Int32 or AutoNumber.</summary>
        public AccessInnerJoin(AccessColumn left, AccessColumn right, params AccessColumn[] columns) {
            Left = left ?? throw new ArgumentNullException(nameof(left));
            Right = right ?? throw new ArgumentNullException(nameof(right));
            if (left.Table == right.Table || left.Document != right.Document)
                throw new ArgumentException("Choose two separate local tables in one document.");
            if (columns == null || columns.Length is < 1 or > 255 || columns.Distinct().Count() != columns.Length ||
                columns.Any(c => c == null || !References(c.Table)))
                throw new ArgumentException("Project 1 to 255 distinct fields from the joined tables.", nameof(columns));
            Columns = columns.ToArray();
            _aliases = new Dictionary<AccessColumn, string>();
            CheckSources(left.Document);
        }

        private AccessInnerJoin(AccessInnerJoin source, AccessColumn field, string alias) {
            Left = source.Left;
            Right = source.Right;
            Columns = source.Columns;
            _aliases = new Dictionary<AccessColumn, string>(source._aliases) { [field] = alias };
        }

        /// <summary>Returns a new projection with a distinct result name for one selected field.</summary>
        public AccessInnerJoin As(AccessColumn field, string alias) {
            if (field == null || !Columns.Contains(field))
                throw new ArgumentException("Choose a projected field.", nameof(field));
            AccessNativeWriter.ValidateName(AccessNamedObject.ValidateName(alias));
            if (Conflicts(alias) || _aliases.Any(p => p.Key != field && StringComparer.OrdinalIgnoreCase.Equals(p.Value, alias)))
                throw new ArgumentException("Choose an alias distinct from source fields and other aliases.", nameof(alias));
            return new AccessInnerJoin(this, field, alias);
        }

        private bool Conflicts(string alias) => Left.Table.Columns.Concat(Right.Table.Columns)
            .Any(c => StringComparer.OrdinalIgnoreCase.Equals(c.Name, alias));

        private void CheckSources(AccessDocument document) {
            foreach (var key in new[] { Left, Right }) {
                key.EnsureAttached();
                if (key.Document != document || !document.Tables.Contains(key.Table) || key.Table.IsLinked || key.Table.IsSystem ||
                    key.DataType is not (AccessDataType.Int32 or AccessDataType.AutoNumber))
                    throw new ArgumentException("Join local Int32 or AutoNumber fields in this document.");
                AccessNativeWriter.ValidateName(key.Table.Name);
                AccessNativeWriter.ValidateName(key.Name);
            }
            foreach (var column in Columns) {
                column.EnsureAttached();
                AccessNativeWriter.ValidateName(column.Name);
            }
        }

        internal override void Validate(AccessDocument document) {
            CheckSources(document);
            if (_aliases.Values.Any(Conflicts) ||
                Columns.Select(c => Alias(c) ?? c.Name).Distinct(StringComparer.OrdinalIgnoreCase).Count() != Columns.Length)
                throw new ArgumentException("Use As to give joined fields unique output names.");
        }

        internal override bool References(AccessTable table) => table == Left.Table || table == Right.Table;
        internal override bool References(AccessColumn field) => field == Left || field == Right || Columns.Contains(field);
        internal override bool Shadows(AccessTable table, string name) =>
            References(table) && _aliases.Values.Contains(name, StringComparer.OrdinalIgnoreCase);
        internal string? Alias(AccessColumn column) => _aliases.TryGetValue(column, out var alias) ? alias : null;
        internal static string Field(AccessColumn column) => $"[{column.Table.Name}].[{column.Name}]";
        internal string Condition => $"{Field(Left)} = {Field(Right)}";
        internal override string Sql => "SELECT " + string.Join(", ", Columns.Select(c =>
            Alias(c) is string name ? $"{Field(c)} AS [{name}]" : Field(c))) +
            $"\nFROM [{Left.Table.Name}] INNER JOIN [{Right.Table.Name}] ON {Condition};";
    }
}
