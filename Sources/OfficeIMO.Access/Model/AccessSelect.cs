namespace OfficeIMO.Access {
    /// <summary>An immutable, single-table projection. Saving writes a query definition and never executes it.</summary>
    public sealed class AccessSelect : AccessQuery {
        private readonly AccessColumn[]? _columns;
        private readonly Dictionary<AccessColumn, (string Name, string Suffix)>? _aliases;
        internal bool HasAliases => _aliases != null;
        internal string? Alias(AccessColumn field) =>
            _aliases != null && _aliases.TryGetValue(field, out var output) ? output.Name : null;

        internal string Output(AccessColumn field) => Field(field) +
            (_aliases != null && _aliases.TryGetValue(field, out var output) ? output.Suffix : "");

        private bool HasAlias(string name) => _aliases != null && _aliases.Values.Any(a => a.Name.Equals(name, StringComparison.OrdinalIgnoreCase));

        /// <summary>Names an explicit output field. UNION ordering uses the first projection's output names.</summary>
        public AccessSelect As(AccessColumn field, string alias) => Project(field, alias, "");

        /// <summary>Replace an explicit Int32 output with a named calculation on that field.</summary>
        /// <remarks>Use a bracketed field followed by integer operations on constants, for example =[Code]*2+1 or =[Code] Mod 10.</remarks>
        public AccessSelect As(AccessColumn field, string alias, AccessExpression expression) {
            CheckField(field);
            if (expression == null) throw new ArgumentNullException(nameof(expression));
            string prefix = $"=[{field.Name}]";
            if (!expression.Source.StartsWith(prefix, StringComparison.Ordinal) || expression.Source.Length == prefix.Length)
                throw new ArgumentException("Calculate from the selected field.", nameof(expression));
            return Project(field, alias, expression.Source.Substring(prefix.Length));
        }

        // A projection retains a single source column and its Int32 type. Validate the
        // same bounded grammar for authored expressions and untrusted catalog records.
        private static bool IsIntegerCalculation(string suffix) {
            int position = 0, operations = 0;
            while (position < suffix.Length) {
                if (++operations > 127) return false;
                bool divisor = suffix[position] == '\\';
                if (divisor || suffix[position] is '+' or '-' or '*') position++;
                else if (string.CompareOrdinal(suffix, position, " Mod ", 0, 5) == 0) {
                    divisor = true;
                    position += 5;
                } else return false;

                int start = position;
                while (position < suffix.Length && suffix[position] is >= '0' and <= '9') position++;
                int length = position - start;
                if (length is < 1 or > 10 || (length > 1 && suffix[start] == '0') ||
                    !int.TryParse(suffix.Substring(start, length), System.Globalization.NumberStyles.None,
                        System.Globalization.CultureInfo.InvariantCulture, out int literal)) return false;
                // Do not admit zero or computed divisors such as [Code]\2*0.
                if (divisor && (literal == 0 || (position < suffix.Length && suffix[position] is not ('+' or '-'))))
                    return false;
            }
            return true;
        }

        internal AccessSelect Project(AccessColumn field, string alias, string suffix) {
            CheckField(field);
            if (suffix.Length != 0 && (field.DataType != AccessDataType.Int32 || !IsIntegerCalculation(suffix)))
                throw new NotSupportedException("Use an Int32 field with integer operations on nonnegative literals and positive literal divisors.");
            AccessNativeWriter.ValidateName(AccessNamedObject.ValidateName(alias));
            if (_columns == null || !_columns.Contains(field))
                throw new ArgumentException("Alias an explicitly projected field.", nameof(field));
            var aliases = _aliases == null
                ? new Dictionary<AccessColumn, (string Name, string Suffix)>()
                : new Dictionary<AccessColumn, (string Name, string Suffix)>(_aliases);
            aliases.Remove(field);
            if (Source.Columns.Any(c => c.Name.Equals(alias, StringComparison.OrdinalIgnoreCase)) ||
                aliases.Values.Any(a => a.Name.Equals(alias, StringComparison.OrdinalIgnoreCase)) || HasParameter(alias))
                throw new ArgumentException("Use an output name distinct from source fields, aliases and parameters.", nameof(alias));
            aliases.Add(field, (alias, suffix));
            return new AccessSelect(this, Filters, Order, aliases);
        }
        internal AccessColumn[] Columns => _columns ?? Source.Columns.ToArray();
        internal bool IsWildcard => _columns == null;
        internal enum WildcardStyle { Bare, BracketedTable, PlainTable }
        private readonly WildcardStyle _style;
        internal string? QualifiedWildcard => _style switch {
            WildcardStyle.BracketedTable => $"[{Source.Name}].*",
            WildcardStyle.PlainTable => Source.Name + ".*",
            _ => null
        };
        internal readonly (AccessColumn Column, AccessQueryParameter Parameter)[] Filters;
        internal readonly AccessQueryOrder Order = AccessQueryOrder.Empty;
        internal AccessTable Source { get; }

        /// <summary>Projects distinct fields from one table in the supplied order.</summary>
        public AccessSelect(params AccessColumn[] columns) {
            if (columns == null) throw new ArgumentNullException(nameof(columns));
            if (columns.Length == 0 || columns.Any(c => c == null || c.Table != columns[0].Table) || columns.Distinct().Count() != columns.Length)
                throw new ArgumentException("Select distinct fields from one table.", nameof(columns));
            _columns = columns.ToArray();
            Source = columns[0].Table;
            Filters = Array.Empty<(AccessColumn, AccessQueryParameter)>();
        }

        /// <summary>Projects every column, including fields added to the table before saving.</summary>
        public static AccessSelect All(AccessTable table) => new AccessSelect(table, WildcardStyle.Bare);

        internal AccessSelect(AccessTable table, WildcardStyle style) {
            Source = table ?? throw new ArgumentNullException(nameof(table));
            table.EnsureAttached();
            if (table.IsLinked || table.IsSystem || table.Columns.Count == 0)
                throw new ArgumentException("Choose a local table with at least one column.", nameof(table));
            _style = style;
            Filters = Array.Empty<(AccessColumn, AccessQueryParameter)>();
        }

        private AccessSelect(AccessSelect projection, (AccessColumn, AccessQueryParameter)[] filters, AccessQueryOrder order,
            Dictionary<AccessColumn, (string Name, string Suffix)>? aliases = null) {
            _aliases = aliases ?? projection._aliases;
            _columns = projection._columns;
            Source = projection.Source;
            _style = projection._style;
            Filters = filters;
            Order = order;
        }

        /// <summary>Requires equality to a new parameter of the field's type. Multiple conditions are combined with AND.</summary>
        public AccessSelect WhereEqual(AccessColumn field, string parameterName) {
            CheckField(field);
            if (HasParameter(parameterName) || HasAlias(parameterName)) throw new ArgumentException("Use distinct parameter and output names.", nameof(parameterName));
            if (Filters.Length >= 255) throw new InvalidOperationException("A select can declare at most 255 parameters.");
            var parameter = AccessQueryParameter.ForField(field, parameterName);
            return new AccessSelect(this, Filters.Concat(new[] { (field, parameter) }).ToArray(), Order);
        }

        /// <summary>Sets the first ordering field and replaces any prior ordering.</summary>
        public AccessSelect OrderBy(AccessColumn field, bool descending = false) =>
            new AccessSelect(this, Filters, Order.Add(this, field, descending, projected: false, append: false));

        /// <summary>Appends a distinct field to break ties in the existing ordering.</summary>
        public AccessSelect ThenBy(AccessColumn field, bool descending = false) =>
            new AccessSelect(this, Filters, Order.Add(this, field, descending, projected: false, append: true));

        internal void CheckSort(AccessColumn field) {
            CheckField(field);
            if (field.DataType is not (AccessDataType.AutoNumber or AccessDataType.Byte or AccessDataType.Int16 or
                AccessDataType.Int32 or AccessDataType.Single or AccessDataType.Double or AccessDataType.Decimal or
                AccessDataType.Currency or AccessDataType.DateTime or AccessDataType.Boolean or AccessDataType.Guid or
                AccessDataType.ShortText))
                throw new NotSupportedException("The field type is unsupported for saved query ordering.");
        }

        private void CheckField(AccessColumn field) {
            if (field == null) throw new ArgumentNullException(nameof(field));
            field.EnsureAttached();
            if (field.Table != Source) throw new ArgumentException("The field belongs to another table.", nameof(field));
        }

        internal override void Validate(AccessDocument document) {
            Source.EnsureAttached();
            if (Source.Document != document || !document.Tables.Contains(Source))
                throw new ArgumentException("Select from a table in this document.");
            if (Source.Columns.Count == 0) throw new InvalidOperationException("The query source has no columns.");
            foreach (var column in Columns) CheckField(column);
            if (HasAliases && Source.Columns.Any(c => HasAlias(c.Name)))
                throw new ArgumentException("An output alias conflicts with a source field.");
            foreach (var key in Order.Keys) CheckSort(key.Field);
            foreach (var filter in Filters) filter.Parameter.Validate(filter.Column);
        }

        internal override bool References(AccessTable table) => Source == table;
        internal override bool Shadows(AccessTable table, string name) => Source == table && (HasParameter(name) || HasAlias(name));
        internal override IEnumerable<AccessQueryParameter> Parameters => Filters.Select(f => f.Parameter);
        internal override bool References(AccessColumn field) =>
            (IsWildcard ? field.Table == Source : Columns.Contains(field)) || Order.Keys.Any(key => key.Field == field) || Filters.Any(f => f.Column == field);

        internal bool HasParameter(string name) =>
            Filters.Any(f => StringComparer.OrdinalIgnoreCase.Equals(f.Parameter.Name, name));

        internal string Field(AccessColumn column) => $"[{Source.Name}].[{column.Name}]";
        internal string Predicate => string.Join(" AND ", Filters.Select(f => $"{Field(f.Column)} = [{f.Parameter.Name}]"));
        internal override string Sql {
            get {
                return AccessQueryParameter.Declare(Parameters) +
                    "SELECT " + (IsWildcard ? QualifiedWildcard ?? "*" : string.Join(", ", Columns.Select(c => Alias(c) is string name ? Output(c) + $" AS [{name}]" : Field(c)))) + $"\nFROM [{Source.Name}]" +
                    (Filters.Length == 0 ? "" : "\nWHERE " + Predicate) +
                    Order.Sql + ";";
            }
        }
    }
}
