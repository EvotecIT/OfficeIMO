namespace OfficeIMO.Access {
    /// <summary>A saved equality join between two local tables. The document never executes the query.</summary>
    public sealed class AccessJoin : AccessQuery {
        internal const int MaximumKeys = 10;
        private readonly (AccessColumn Left, AccessColumn Right)[] _keys;
        internal AccessColumn LeftKey => _keys[0].Left;
        internal AccessColumn RightKey => _keys[0].Right;
        internal AccessColumn[] Columns { get; }
        private readonly Dictionary<AccessColumn, string> _aliases;
        private readonly (AccessColumn Column, AccessQueryParameter Parameter)[] _filters =
            Array.Empty<(AccessColumn, AccessQueryParameter)>();
        internal AccessQueryOrder Order { get; } = AccessQueryOrder.Empty;

        internal enum JoinKind { Inner = 1, Left = 2, Right = 3 }
        internal JoinKind Kind { get; }

        /// <summary>Selects matching rows from both tables using matching scalar keys. AutoNumber and Int32 are interchangeable.</summary>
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
            if (left == null) throw new ArgumentNullException(nameof(left));
            if (right == null) throw new ArgumentNullException(nameof(right));
            _keys = new[] { (left, right) };
            if (left.Table == right.Table || left.Document != right.Document)
                throw new ArgumentException("Choose two separate local tables in one document.");
            if (columns == null || columns.Length is < 1 or > 255 || columns.Distinct().Count() != columns.Length ||
                columns.Any(c => c == null || !References(c.Table)))
                throw new ArgumentException("Project 1 to 255 distinct fields from the joined tables.", nameof(columns));
            Columns = columns.ToArray();
            _aliases = new Dictionary<AccessColumn, string>();
            CheckSources(left.Document);
        }

        private AccessJoin(AccessJoin source, Dictionary<AccessColumn, string>? aliases = null,
            (AccessColumn, AccessQueryParameter)[]? filters = null, AccessQueryOrder? order = null,
            (AccessColumn Left, AccessColumn Right)[]? keys = null) {
            Kind = source.Kind;
            _keys = keys ?? source._keys;
            Columns = source.Columns;
            _aliases = aliases ?? source._aliases;
            _filters = filters ?? source._filters;
            Order = order ?? source.Order;
        }

        /// <summary>Adds an equality to the join condition. Supply up to ten distinct key pairs in the original table order.</summary>
        public AccessJoin AndOn(AccessColumn left, AccessColumn right) {
            if (left == null) throw new ArgumentNullException(nameof(left));
            if (right == null) throw new ArgumentNullException(nameof(right));
            if (left.Table != LeftKey.Table || right.Table != RightKey.Table)
                throw new ArgumentException("Supply join fields in the original left and right table order.");
            if (_keys.Any(k => k.Left == left || k.Right == right))
                throw new ArgumentException("Choose a new key field on each side of the join.");
            if (_keys.Length >= MaximumKeys) throw new InvalidOperationException("A join supports up to ten key pairs.");
            var result = new AccessJoin(this, keys: _keys.Concat(new[] { (left, right) }).ToArray());
            result.CheckSources(LeftKey.Document);
            return result;
        }

        /// <summary>Returns a new projection with a distinct result name for one selected field.</summary>
        public AccessJoin As(AccessColumn field, string alias) {
            if (field == null || !Columns.Contains(field))
                throw new ArgumentException("Choose a projected field.", nameof(field));
            AccessNativeWriter.ValidateName(AccessNamedObject.ValidateName(alias));
            if (Conflicts(alias) || HasParameter(alias) || _aliases.Any(p => p.Key != field && StringComparer.OrdinalIgnoreCase.Equals(p.Value, alias)))
                throw new ArgumentException("Choose an alias distinct from source fields and other aliases.", nameof(alias));
            return new AccessJoin(this, aliases: new Dictionary<AccessColumn, string>(_aliases) { [field] = alias });
        }

        /// <summary>Adds a typed WHERE equality on either table after joining. Multiple filters use AND.</summary>
        public AccessJoin WhereEqual(AccessColumn field, string parameterName) {
            CheckField(field);
            var parameter = AccessQueryParameter.ForField(field, parameterName);
            if (Conflicts(parameterName) || Shadows(field.Table, parameterName))
                throw new ArgumentException("Choose a parameter name distinct from fields, aliases and other parameters.", nameof(parameterName));
            if (_filters.Length >= 255) throw new InvalidOperationException("A join can declare at most 255 parameters.");
            return new AccessJoin(this, filters: _filters.Concat(new[] { (field, parameter) }).ToArray());
        }

        /// <summary>Orders the result by a field of either table, replacing any previous ordering.</summary>
        public AccessJoin OrderBy(AccessColumn field, bool descending = false) => Sort(field, descending, false);

        /// <summary>Appends a distinct field from either table as a tie breaker.</summary>
        public AccessJoin ThenBy(AccessColumn field, bool descending = false) => Sort(field, descending, true);

        private AccessJoin Sort(AccessColumn field, bool descending, bool append) {
            CheckField(field);
            if (append && Order.Keys.Count >= 255) throw new InvalidOperationException("Use at most 255 join sort fields.");
            return new AccessJoin(this, order: Order.AddField(field, descending, append));
        }

        private void CheckField(AccessColumn field) {
            if (field == null || !References(field.Table))
                throw new ArgumentException("Choose a field from either joined table.", nameof(field));
            field.EnsureAttached();
            AccessNativeWriter.ValidateName(field.Name);
        }

        private bool HasParameter(string name) => Parameters.Any(p => StringComparer.OrdinalIgnoreCase.Equals(p.Name, name));

        private bool Conflicts(string alias) => LeftKey.Table.Columns.Concat(RightKey.Table.Columns)
            .Any(c => StringComparer.OrdinalIgnoreCase.Equals(c.Name, alias));

        private void CheckSources(AccessDocument document) {
            foreach (var pair in _keys) {
                CheckKey(pair.Left);
                CheckKey(pair.Right);
                if (KeyType(pair.Left) != KeyType(pair.Right))
                    throw new ArgumentException("Join fields must have matching types. AutoNumber matches Int32.");
            }
            static AccessDataType KeyType(AccessColumn field) {
                return field.DataType == AccessDataType.AutoNumber ? AccessDataType.Int32 : field.DataType;
            }
            void CheckKey(AccessColumn key) {
                key.EnsureAttached();
                if (key.Document != document || !document.Tables.Contains(key.Table) || key.Table.IsLinked || key.Table.IsSystem ||
                    key.IsCalculated || KeyType(key) is not (AccessDataType.Byte or AccessDataType.Int16 or AccessDataType.Int32
                        or AccessDataType.Single or AccessDataType.Double or AccessDataType.Currency or AccessDataType.DateTime
                        or AccessDataType.Boolean or AccessDataType.Guid or AccessDataType.ShortText))
                    throw new ArgumentException("Join stored scalar fields from local tables in this document.");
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
            foreach (var filter in _filters) {
                CheckField(filter.Column);
                filter.Parameter.Validate(filter.Column);
                if (Conflicts(filter.Parameter.Name))
                    throw new ArgumentException("A parameter conflicts with a joined field.");
            }
            foreach (var sort in Order.Keys) {
                CheckField(sort.Field);
                AccessQueryOrder.ValidateType(sort.Field);
            }
            if (_aliases.Values.Any(Conflicts) ||
                Columns.Select(c => Alias(c) ?? c.Name).Distinct(StringComparer.OrdinalIgnoreCase).Count() != Columns.Length)
                throw new ArgumentException("Use As to give joined fields unique output names.");
        }

        internal override bool References(AccessTable table) => table == LeftKey.Table || table == RightKey.Table;
        internal override bool References(AccessColumn field) => Columns.Contains(field) ||
            _keys.Any(k => k.Left == field || k.Right == field) ||
            _filters.Any(f => f.Column == field) || Order.Keys.Any(k => k.Field == field);
        internal override bool Shadows(AccessTable table, string name) =>
            References(table) && (HasParameter(name) || _aliases.Values.Contains(name, StringComparer.OrdinalIgnoreCase));
        internal override IEnumerable<AccessQueryParameter> Parameters => _filters.Select(f => f.Parameter);
        internal string? Predicate => _filters.Length == 0 ? null : string.Join(" AND ",
            _filters.Select(f => $"{Field(f.Column)} = [{f.Parameter.Name}]"));
        internal string? Alias(AccessColumn column) => _aliases.TryGetValue(column, out var alias) ? alias : null;
        internal static string Field(AccessColumn column) => $"[{column.Table.Name}].[{column.Name}]";
        internal IEnumerable<string> Conditions => _keys.Select(k => $"{Field(k.Left)} = {Field(k.Right)}");
        private string Condition => string.Join(" AND ", Conditions);
        internal override string Sql => AccessQueryParameter.Declare(Parameters) + SelectSql;
        internal string SelectSql => "SELECT " + string.Join(", ", Columns.Select(c =>
            Alias(c) is string name ? $"{Field(c)} AS [{name}]" : Field(c))) +
            $"\nFROM [{LeftKey.Table.Name}] {Kind.ToString().ToUpperInvariant()} JOIN [{RightKey.Table.Name}] ON {Condition}" +
            (Predicate is string predicate ? "\nWHERE " + predicate : "") + Order.Sql + ";";
    }
}
