namespace OfficeIMO.Access {
    /// <summary>An immutable, single-table projection. Saving writes a query definition and never executes it.</summary>
    public sealed class AccessSelect : AccessQuery {
        private readonly AccessColumn[]? _columns;
        private readonly Dictionary<AccessColumn, (string Name, AccessProjectionCalculation? Calculation)>? _aliases;
        internal bool HasAliases => _aliases != null;
        internal string? Alias(AccessColumn field) =>
            _aliases != null && _aliases.TryGetValue(field, out var output) ? output.Name : null;

        internal AccessDataType OutputType(AccessColumn field) =>
            _aliases != null && _aliases.TryGetValue(field, out var output) && output.Calculation != null
                ? output.Calculation.ResultType(field) : field.DataType;

        internal string Output(AccessColumn field) => _aliases != null && _aliases.TryGetValue(field, out var output) &&
            output.Calculation != null ? output.Calculation.Sql(this, field) : Field(field);

        private bool HasAlias(string name) => _aliases != null && _aliases.Values.Any(a => a.Name.Equals(name, StringComparison.OrdinalIgnoreCase));

        /// <summary>Names an explicit output field. UNION ordering uses the first projection's output names.</summary>
        public AccessSelect As(AccessColumn field, string alias) => Project(field, alias, "", Array.Empty<AccessProjectionCalculation.Function>());

        /// <summary>Replace an explicit output with a named calculation. The output type follows the operators, operands and functions.</summary>
        /// <remarks>Use local fields and integer constants, for example =[Price]*[Units], =[Distance]/1000 or =Abs([Code] Mod 10). Use Len, Trim, LTrim, RTrim, UCase, LCase, Left, Right or Mid on Short Text with literal substring positions and lengths and Year, Month, Day, Hour, Minute or Second on Date/Time. Wrap numeric results in Abs, Fix, Int or Sgn.</remarks>
        public AccessSelect As(AccessColumn field, string alias, AccessExpression expression) {
            CheckField(field);
            if (expression == null) throw new ArgumentNullException(nameof(expression));
            string core = AccessProjectionCalculation.Unwrap(expression.Source.Substring(1), out var functions);
            string prefix = $"[{field.Name}]";
            if (!core.StartsWith(prefix, StringComparison.Ordinal) || (functions.Length == 0 && core.Length == prefix.Length))
                throw new ArgumentException("Calculate from the selected field.", nameof(expression));
            return Project(field, alias, core.Substring(prefix.Length), functions);
        }

        internal AccessSelect Project(AccessColumn field, string alias, string suffix, AccessProjectionCalculation.Function[] functions, bool qualified = false) {
            CheckField(field);
            var calculation = suffix.Length == 0 && functions.Length == 0 ? null : AccessProjectionCalculation.Parse(field, suffix, qualified, functions);
            AccessNativeWriter.ValidateName(AccessNamedObject.ValidateName(alias));
            if (_columns == null || !_columns.Contains(field))
                throw new ArgumentException("Alias an explicitly projected field.", nameof(field));
            var aliases = _aliases == null
                ? new Dictionary<AccessColumn, (string Name, AccessProjectionCalculation? Calculation)>()
                : new Dictionary<AccessColumn, (string Name, AccessProjectionCalculation? Calculation)>(_aliases);
            aliases.Remove(field);
            if (Source.Columns.Any(c => c.Name.Equals(alias, StringComparison.OrdinalIgnoreCase)) ||
                aliases.Values.Any(a => a.Name.Equals(alias, StringComparison.OrdinalIgnoreCase)) || HasParameter(alias))
                throw new ArgumentException("Use an output name distinct from source fields, aliases and parameters.", nameof(alias));
            aliases.Add(field, (alias, calculation));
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
            Dictionary<AccessColumn, (string Name, AccessProjectionCalculation? Calculation)>? aliases = null) {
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
            AccessQueryOrder.ValidateType(field);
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
            if (_aliases != null)
                foreach (var output in _aliases.Values)
                    if (output.Calculation != null)
                        foreach (var field in output.Calculation.Fields) CheckField(field);
            if (HasAliases && Source.Columns.Any(c => HasAlias(c.Name)))
                throw new ArgumentException("An output alias conflicts with a source field.");
            foreach (var key in Order.Keys) CheckSort(key.Field);
            foreach (var filter in Filters) filter.Parameter.Validate(filter.Column);
        }

        internal override bool References(AccessTable table) => Source == table;
        internal override bool Shadows(AccessTable table, string name) => Source == table && (HasParameter(name) || HasAlias(name));
        internal override IEnumerable<AccessQueryParameter> Parameters => Filters.Select(f => f.Parameter);
        internal override bool References(AccessColumn field) =>
            (IsWildcard ? field.Table == Source : Columns.Contains(field)) ||
            (_aliases != null && _aliases.Values.Any(a => a.Calculation?.Fields.Contains(field) == true)) ||
            Order.Keys.Any(key => key.Field == field) || Filters.Any(f => f.Column == field);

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
