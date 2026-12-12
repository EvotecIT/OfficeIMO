namespace OfficeIMO.Access {
    /// <summary>An immutable, single-table projection. Saving writes a query definition and never executes it.</summary>
    public sealed class AccessSelect : AccessQuery {
        internal readonly AccessColumn[] Columns;
        internal readonly (AccessColumn Column, AccessQueryParameter Parameter)[] Filters;
        internal readonly AccessQueryOrder Order = AccessQueryOrder.Empty;
        internal AccessTable Source => Columns[0].Table;

        /// <summary>Projects distinct fields from one table in the supplied order.</summary>
        public AccessSelect(params AccessColumn[] columns) {
            if (columns == null) throw new ArgumentNullException(nameof(columns));
            if (columns.Length == 0 || columns.Any(c => c == null || c.Table != columns[0].Table) || columns.Distinct().Count() != columns.Length)
                throw new ArgumentException("Select distinct fields from one table.", nameof(columns));
            Columns = columns.ToArray();
            Filters = Array.Empty<(AccessColumn, AccessQueryParameter)>();
        }

        private AccessSelect(AccessColumn[] columns, (AccessColumn, AccessQueryParameter)[] filters, AccessQueryOrder order) {
            Columns = columns;
            Filters = filters;
            Order = order;
        }

        /// <summary>Requires equality to a new parameter of the field's type. Multiple conditions are combined with AND.</summary>
        public AccessSelect WhereEqual(AccessColumn field, string parameterName) {
            CheckField(field);
            if (HasParameter(parameterName)) throw new ArgumentException("Use distinct parameter names.", nameof(parameterName));
            if (Filters.Length >= 255) throw new InvalidOperationException("A select can declare at most 255 parameters.");
            var parameter = AccessQueryParameter.ForField(field, parameterName);
            return new AccessSelect(Columns, Filters.Concat(new[] { (field, parameter) }).ToArray(), Order);
        }

        /// <summary>Sets the first ordering field and replaces any prior ordering.</summary>
        public AccessSelect OrderBy(AccessColumn field, bool descending = false) =>
            new AccessSelect(Columns, Filters, Order.Add(this, field, descending, projected: false, append: false));

        /// <summary>Appends a distinct field to break ties in the existing ordering.</summary>
        public AccessSelect ThenBy(AccessColumn field, bool descending = false) =>
            new AccessSelect(Columns, Filters, Order.Add(this, field, descending, projected: false, append: true));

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
            foreach (var column in Columns) CheckField(column);
            foreach (var key in Order.Keys) CheckSort(key.Field);
            foreach (var filter in Filters) filter.Parameter.Validate(filter.Column);
        }

        internal override bool References(AccessTable table) => Source == table;
        internal override bool Shadows(AccessTable table, string name) => Source == table && HasParameter(name);
        internal override IEnumerable<AccessQueryParameter> Parameters => Filters.Select(f => f.Parameter);
        internal override bool References(AccessColumn field) =>
            Columns.Contains(field) || Order.Keys.Any(key => key.Field == field) || Filters.Any(f => f.Column == field);

        internal bool HasParameter(string name) =>
            Filters.Any(f => StringComparer.OrdinalIgnoreCase.Equals(f.Parameter.Name, name));

        internal string Field(AccessColumn column) => $"[{Source.Name}].[{column.Name}]";
        internal string Predicate => string.Join(" AND ", Filters.Select(f => $"{Field(f.Column)} = [{f.Parameter.Name}]"));
        internal override string Sql {
            get {
                return AccessQueryParameter.Declare(Parameters) +
                    "SELECT " + string.Join(", ", Columns.Select(Field)) + $"\nFROM [{Source.Name}]" +
                    (Filters.Length == 0 ? "" : "\nWHERE " + Predicate) +
                    Order.Sql + ";";
            }
        }
    }
}
