namespace OfficeIMO.Access {
    /// <summary>A saved equality join between two local tables. The document never executes the query.</summary>
    public sealed class AccessJoin : AccessQuery {
        internal AccessColumn LeftKey { get; }
        internal AccessColumn RightKey { get; }
        internal AccessColumn[] Columns { get; }
        private readonly Dictionary<AccessColumn, string> _aliases;

        internal enum JoinKind { Inner = 1, Left = 2, Right = 3 }
        internal JoinKind Kind { get; }

        /// <summary>Selects matching rows from both tables using Int32 or AutoNumber keys.</summary>
        public static AccessJoin Inner(AccessColumn left, AccessColumn right, params AccessColumn[] columns) =>
            new AccessJoin(JoinKind.Inner, left, right, columns);

        /// <summary>Retains all rows of the left table. Supply nulls for unmatched right fields.</summary>
        public static AccessJoin Left(AccessColumn left, AccessColumn right, params AccessColumn[] columns) =>
            new AccessJoin(JoinKind.Left, left, right, columns);

        /// <summary>Retains all rows of the right table. Supply nulls for unmatched left fields.</summary>
        public static AccessJoin Right(AccessColumn left, AccessColumn right, params AccessColumn[] columns) =>
            new AccessJoin(JoinKind.Right, left, right, columns);

        private AccessJoin(JoinKind kind, AccessColumn left, AccessColumn right, AccessColumn[] columns) {
            Kind = kind;
            LeftKey = left ?? throw new ArgumentNullException(nameof(left));
            RightKey = right ?? throw new ArgumentNullException(nameof(right));
            if (left.Table == right.Table || left.Document != right.Document)
                throw new ArgumentException("Choose two separate local tables in one document.");
            if (columns == null || columns.Length is < 1 or > 255 || columns.Distinct().Count() != columns.Length ||
                columns.Any(c => c == null || !References(c.Table)))
                throw new ArgumentException("Project 1 to 255 distinct fields from the joined tables.", nameof(columns));
            Columns = columns.ToArray();
            _aliases = new Dictionary<AccessColumn, string>();
            CheckSources(left.Document);
        }

        private AccessJoin(AccessJoin source, AccessColumn field, string alias) {
            Kind = source.Kind;
            LeftKey = source.LeftKey;
            RightKey = source.RightKey;
            Columns = source.Columns;
            _aliases = new Dictionary<AccessColumn, string>(source._aliases) { [field] = alias };
        }

        /// <summary>Returns a new projection with a distinct result name for one selected field.</summary>
        public AccessJoin As(AccessColumn field, string alias) {
            if (field == null || !Columns.Contains(field))
                throw new ArgumentException("Choose a projected field.", nameof(field));
            AccessNativeWriter.ValidateName(AccessNamedObject.ValidateName(alias));
            if (Conflicts(alias) || _aliases.Any(p => p.Key != field && StringComparer.OrdinalIgnoreCase.Equals(p.Value, alias)))
                throw new ArgumentException("Choose an alias distinct from source fields and other aliases.", nameof(alias));
            return new AccessJoin(this, field, alias);
        }

        private bool Conflicts(string alias) => LeftKey.Table.Columns.Concat(RightKey.Table.Columns)
            .Any(c => StringComparer.OrdinalIgnoreCase.Equals(c.Name, alias));

        private void CheckSources(AccessDocument document) {
            foreach (var key in new[] { LeftKey, RightKey }) {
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

        internal override bool References(AccessTable table) => table == LeftKey.Table || table == RightKey.Table;
        internal override bool References(AccessColumn field) => field == LeftKey || field == RightKey || Columns.Contains(field);
        internal override bool Shadows(AccessTable table, string name) =>
            References(table) && _aliases.Values.Contains(name, StringComparer.OrdinalIgnoreCase);
        internal string? Alias(AccessColumn column) => _aliases.TryGetValue(column, out var alias) ? alias : null;
        internal static string Field(AccessColumn column) => $"[{column.Table.Name}].[{column.Name}]";
        internal string Condition => $"{Field(LeftKey)} = {Field(RightKey)}";
        internal override string Sql => "SELECT " + string.Join(", ", Columns.Select(c =>
            Alias(c) is string name ? $"{Field(c)} AS [{name}]" : Field(c))) +
            $"\nFROM [{LeftKey.Table.Name}] {Kind.ToString().ToUpperInvariant()} JOIN [{RightKey.Table.Name}] ON {Condition};";
    }
}
