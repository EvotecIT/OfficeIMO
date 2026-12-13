namespace OfficeIMO.Access {
    public sealed partial class AccessDesign {
        private IEnumerable<string> BoundOutputs() =>
            _projection == null ? Array.Empty<string>() : RequiredFields().Keys.AsEnumerable();

        /// <summary>Uses the local table directly, replacing a saved query over the same table.</summary>
        public AccessDesign Bind(AccessTable table) {
            if (table == null) throw new ArgumentNullException(nameof(table));
            foreach (string name in BoundOutputs()) {
                var output = _projection!.Resolve(name);
                if (output.Column.Table != table || output.Name != output.Column.Name || output.Type != output.Column.DataType)
                    throw new InvalidOperationException("Remove aliased or calculated bindings or provide an explicit column map before binding a table.");
            }
            UseTable(table);
            if (GroupField != null) GroupField = new ReportKey(GroupField.Column);
            if (OrderField != null) OrderField = new ReportKey(OrderField.Column);
            for (int i = 0; i < Controls.Count; i++)
                if (Controls[i].Output != null) Controls[i] = Controls[i] with { Output = null };
            Query = null;
            _projection = null;
            return this;
        }

        /// <summary>Uses a saved SELECT, grouped totals query, two-table join or UNION. Its projection must retain the layout’s first source table
        /// and expose every referenced field. Bind text boxes, grouping and sorting by output name when multiple outputs share one column. Supply values under query output names.</summary>
        public AccessDesign Bind(AccessQueryDefinition query) {
            if (query == null) throw new ArgumentNullException(nameof(query));
            query.EnsureAttached();
            var projection = AccessNativeWriter.RequireRecordProjection(query.Document, query);
            foreach (string name in BoundOutputs()) {
                if (projection.Resolve(name) != _projection!.Resolve(name))
                    throw new ArgumentException("Retain the source column and type of each named output.", nameof(query));
            }
            foreach (var control in Controls) {
                if (control.Output == null && control.Field != null) projection.Resolve(control.Field);
                if (control.Expression != null)
                    ValidateCalculationFields(control.Expression, projection, control.Name, control.Section);
            }
            if (GroupField is { Output: null } group) projection.Resolve(group.Column);
            if (OrderField is { Output: null } order) projection.Resolve(order.Column);
            UseTable(projection.Outputs[0].Column.Table);
            Query = query;
            _projection = projection;
            return this;
        }

        private void UseField(AccessColumn field) {
            if (_projection == null) UseTable(field.Table);
            else _projection.OutputName(field);
        }

        private AccessDesign UseTable(AccessTable table) {
            table.EnsureAttached();
            if (Source != null && Source != table) throw new ArgumentException("Bind to one table.", nameof(table));
            Source = table;
            return this;
        }

        /// <summary>Clears the source of a static layout. First remove field bindings, calculations, groups and ordering.</summary>
        public AccessDesign Unbind() {
            if (GroupField != null || OrderField != null || Controls.Any(c => c.Field != null || c.Expression != null))
                throw new InvalidOperationException("Remove bound and calculated controls, grouping and ordering before clearing the record source.");
            Source = null;
            Query = null;
            _projection = null;
            return this;
        }

        /// <summary>Changes tables by mapping each referenced column to a distinct column of the same type.</summary>
        public AccessDesign Bind(AccessTable table, IReadOnlyDictionary<AccessColumn, AccessColumn> fieldMap) =>
            MapSource(table, null, fieldMap, static (fields, field) => fields.Resolve(field));

        /// <summary>Changes to a saved query using unambiguous source and target columns.</summary>
        public AccessDesign Bind(AccessQueryDefinition query, IReadOnlyDictionary<AccessColumn, AccessColumn> fieldMap) =>
            MapSource(null, query ?? throw new ArgumentNullException(nameof(query)), fieldMap, static (fields, field) => fields.Resolve(field));

        /// <summary>Maps every required output name to a distinct column name on the new table.</summary>
        public AccessDesign Bind(AccessTable table, IReadOnlyDictionary<string, string> outputMap) =>
            MapSource(table, null, outputMap, static (fields, name) => fields.Resolve(name));

        /// <summary>Maps every required output name to a distinct result name of the same type on the new saved query.</summary>
        public AccessDesign Bind(AccessQueryDefinition query, IReadOnlyDictionary<string, string> outputMap) =>
            MapSource(null, query ?? throw new ArgumentNullException(nameof(query)), outputMap, static (fields, name) => fields.Resolve(name));

        private AccessDesign MapSource<T>(AccessTable? table, AccessQueryDefinition? query, IReadOnlyDictionary<T, T> map,
            Func<AccessRecordProjection, T, AccessRecordProjection.Output> resolve) where T : class {
            if (map == null) throw new ArgumentNullException(nameof(map));
            if (Source == null) throw new InvalidOperationException("Bind the original record source before mapping fields.");
            Source.EnsureAttached();
            AccessRecordProjection? projection = null;
            if (query != null) {
                query.EnsureAttached();
                projection = AccessNativeWriter.RequireRecordProjection(query.Document, query);
                table = projection.Outputs[0].Column.Table;
            }
            if (table == null) throw new ArgumentNullException(nameof(table));
            table.EnsureAttached();
            if (table.Document != Source.Document || table.IsLinked || table.IsSystem)
                throw new ArgumentException("Choose a local table in the same document.", nameof(table));

            var required = RequiredFields();
            if (map.Count != required.Count)
                throw new ArgumentException("Map each required field exactly once.", nameof(map));
            var original = _projection ?? new AccessRecordProjection(Source.Columns);
            var target = projection ?? new AccessRecordProjection(table.Columns);
            var bindings = new Dictionary<string, AccessRecordProjection.Output>(StringComparer.OrdinalIgnoreCase);
            var targets = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var names = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            foreach (var pair in map) {
                if (pair.Key == null || pair.Value == null) throw new ArgumentException("Supply non-null fields.", nameof(map));
                var from = resolve(original, pair.Key);
                var to = resolve(target, pair.Value);
                if (!required.ContainsKey(from.Name) || from.Type != to.Type || !targets.Add(to.Name) || bindings.ContainsKey(from.Name))
                    throw new ArgumentException("Use required source fields and distinct projected targets of matching types.", nameof(map));
                from.Column.EnsureAttached();
                to.Column.EnsureAttached();
                ValidateBindingName(to.Name);
                bindings.Add(from.Name, to);
                names.Add(from.Name, to.Name);
            }

            // Resolve everything before changing the layout. Page numbers belong to
            // pagination and must never be treated as names in the row projection.
            string? Alias(AccessRecordProjection.Output field) => query != null ? field.Name : null;
            ReportKey? MapKey(ReportKey? key) {
                if (key == null) return null;
                var output = bindings[OutputName(key)];
                return new ReportKey(output.Column, Alias(output));
            }
            var group = MapKey(GroupField);
            var order = MapKey(OrderField);
            var controls = Controls.ToArray();
            for (int i = 0; i < controls.Length; i++) {
                var control = controls[i];
                if (control.Field is AccessColumn field) {
                    var output = bindings[control.Output ?? OutputName(field)];
                    controls[i] = control with { Field = output.Column, Output = Alias(output) };
                }
                if (control.Expression is AccessExpression expression &&
                    control.Section is not (AccessSection.PageHeader or AccessSection.PageFooter))
                    controls[i] = control with { Expression = expression.MapFields(names) };
            }
            Source = table;
            Query = query;
            _projection = projection;
            GroupField = group;
            OrderField = order;
            for (int i = 0; i < controls.Length; i++) Controls[i] = controls[i];
            return this;
        }
    }
}
