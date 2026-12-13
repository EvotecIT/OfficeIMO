namespace OfficeIMO.Access {
    public sealed partial class AccessDesign {
        private IEnumerable<string> NamedOutputs() {
            if (GroupField?.Output != null) yield return GroupField.Output;
            if (OrderField?.Output != null) yield return OrderField.Output;
            foreach (var control in Controls)
                if (control.Output != null) yield return control.Output;
        }

        /// <summary>Uses the local table directly, replacing a saved query over the same table.</summary>
        public AccessDesign Bind(AccessTable table) {
            if (table == null) throw new ArgumentNullException(nameof(table));
            foreach (string name in NamedOutputs()) {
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
            foreach (string name in NamedOutputs()) {
                if (projection.Resolve(name) != _projection!.Resolve(name))
                    throw new ArgumentException("Retain the source column and type of each named output.", nameof(query));
            }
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
        public AccessDesign Bind(AccessTable table, IReadOnlyDictionary<AccessColumn, AccessColumn> fieldMap) {
            if (table == null) throw new ArgumentNullException(nameof(table));
            return MapSource(table, null, null, fieldMap);
        }

        /// <summary>Changes to a saved SELECT, two-table join or UNION. Map each referenced column to a column of the first projection.</summary>
        public AccessDesign Bind(AccessQueryDefinition query, IReadOnlyDictionary<AccessColumn, AccessColumn> fieldMap) {
            if (query == null) throw new ArgumentNullException(nameof(query));
            query.EnsureAttached();
            var projection = AccessNativeWriter.RequireRecordProjection(query.Document, query);
            return MapSource(projection.Outputs[0].Column.Table, query, projection, fieldMap);
        }

        private AccessDesign MapSource(AccessTable table, AccessQueryDefinition? query, AccessRecordProjection? projection,
            IReadOnlyDictionary<AccessColumn, AccessColumn> fieldMap) {
            if (fieldMap == null) throw new ArgumentNullException(nameof(fieldMap));
            if (Source == null) throw new InvalidOperationException("Bind the original record source before mapping fields.");
            Source.EnsureAttached();
            table.EnsureAttached();
            if (table.Document != Source.Document || table.IsLinked || table.IsSystem)
                throw new ArgumentException("Choose a local table in the same document.", nameof(table));

            var required = RequiredFields();
            if (fieldMap.Count != required.Count)
                throw new ArgumentException("Map each required field exactly once.", nameof(fieldMap));
            var columns = new Dictionary<AccessColumn, AccessColumn>();
            var targets = new HashSet<AccessColumn>();
            var names = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            foreach (var pair in fieldMap) {
                var from = pair.Key;
                var to = pair.Value;
                if (from == null || to == null || !(_projection?.Contains(from) ?? Source.Columns.Contains(from)) || !required.ContainsKey(OutputName(from)) ||
                    (projection == null ? to.Table != table : !projection.Contains(to)) ||
                    OutputType(from) != (projection?.OutputType(to) ?? to.DataType) || !targets.Add(to))
                    throw new ArgumentException("Use required source columns and distinct projected targets of matching types.", nameof(fieldMap));
                from.EnsureAttached();
                to.EnsureAttached();
                var output = projection?.OutputName(to) ?? to.Name;
                ValidateBindingName(output);
                columns.Add(from, to);
                names.Add(OutputName(from), output);
            }

            // Stage all replacements before changing the layout. Parsing a longer
            // expression can fail, and a caller may reuse this design after a failure.
            var group = GroupField == null ? null : new ReportKey(columns[GroupField.Column]);
            var order = OrderField == null ? null : new ReportKey(columns[OrderField.Column]);
            var controls = Controls.ToArray();
            for (int i = 0; i < controls.Length; i++) {
                if (controls[i].Field is AccessColumn field) {
                    controls[i] = controls[i] with { Field = columns[field], Output = null };
                }
                if (controls[i].Expression is AccessExpression expression) controls[i] = controls[i] with { Expression = expression.MapFields(names) };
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
