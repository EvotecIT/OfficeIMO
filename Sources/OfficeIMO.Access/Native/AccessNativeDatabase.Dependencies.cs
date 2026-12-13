namespace OfficeIMO.Access {
    internal sealed partial class AccessNativeDatabase {
        internal void LoadDependencies() {
            List<AccessDependency> dependencies = new List<AccessDependency>();
            AccessNamedObject[] rowSources = _document.Tables.Cast<AccessNamedObject>().Concat(_document.Queries).ToArray();
            void Add(Guid source, string kind, string reference, AccessRecordProjection? fields = null) {
                if (fields != null) {
                    dependencies.Add(new AccessDependency(source, kind, reference, fields.Find(reference)?.Id));
                    return;
                }
                AccessNamedObject[] matches = rowSources.Where(x => StringComparer.OrdinalIgnoreCase.Equals(x.Name, reference)).ToArray();
                dependencies.Add(new AccessDependency(source, kind, reference, matches.Length == 1 ? matches[0].Id : (Guid?)null));
            }
            foreach (var query in _document.Queries) {
                foreach (var reference in query.NativeRecords.Where(x => x.Attribute == 5 && x.Name1 != null))
                    Add(query.Id, "query-table", reference.Name1!);
                if (query.NativeFlags != 0x80) continue;
                try {
                    var union = AccessNativeWriter.RequireCanonicalUnion(_document, query);
                    foreach (var source in union.Sources) Add(query.Id, "query-table", source.Name);
                } catch (Exception ex) when (ex is NotSupportedException or ArgumentException or InvalidOperationException) {
                    // SQL outside the typed grammar cannot establish table dependencies.
                }
            }
            var projections = new Dictionary<string, AccessRecordProjection>(StringComparer.OrdinalIgnoreCase);
            AccessRecordProjection Fields(string name) {
                if (projections.TryGetValue(name, out var cached)) return cached;
                var matches = rowSources.Where(s => s.Name.Equals(name, StringComparison.OrdinalIgnoreCase)).Take(2).ToArray();
                var result = AccessRecordProjection.Empty;
                if (matches.Length == 1 && matches[0] is AccessTable table)
                    result = new AccessRecordProjection(table.Columns);
                if (matches.Length == 1 && matches[0] is AccessQueryDefinition query) {
                    try {
                        result = AccessNativeWriter.RequireRecordProjection(_document, query);
                    } catch (Exception ex) when (ex is NotSupportedException or ArgumentException or InvalidOperationException) {
                        // Opaque query definitions do not establish local field identities.
                    }
                }
                projections.Add(name, result);
                return result;
            }
            foreach (AccessDesigner? obj in _document.Forms.Concat(_document.Reports)) {
                if (obj.Definition == null) continue;
                string? recordSource = obj.Definition.RecordSource;
                if (recordSource != null) Add(obj.Id, "record-source", recordSource);
                var columns = recordSource == null ? AccessRecordProjection.Empty : Fields(recordSource);
                var pageControls = new HashSet<AccessDesignerNode>(obj.Definition.Children
                    .Where(section => obj.Definition.NativeKind == 151 && section.NativeKind is 155 or 156)
                    .SelectMany(section => section.Children));
                foreach (AccessDesignerNode node in obj.Definition.DescendantsAndSelf()) {
                    foreach (var binding in node.EventBindings) {
                        if (AccessMacroCollection.IsBindableName(binding.Expression))
                            dependencies.Add(new AccessDependency(obj.Id, "event-macro", binding.Expression,
                                _document.Macros.ResolveBinding(binding.Expression)?.Id));
                    }
                    if (node.GroupSource != null) Add(obj.Id, "group-source", node.GroupSource, columns);
                    else if (node.OrderSource != null) Add(obj.Id, "order-source", node.OrderSource, columns);
                    else if (node.ControlSource is string source) {
                        if (source.Length <= 4096 && source.StartsWith("=", StringComparison.Ordinal)) {
                            try {
                                var expression = AccessExpression.Parse(source);
                                foreach (var field in expression.Fields.Union(expression.AggregateFields, StringComparer.OrdinalIgnoreCase))
                                    if (!pageControls.Contains(node) || !field.Equals("Page", StringComparison.OrdinalIgnoreCase) ||
                                        columns.Find(field) != null || expression.HasAggregate)
                                        Add(obj.Id, "expression-field", field, columns);
                            } catch (Exception ex) when (ex is FormatException or NotSupportedException) {
                                // Keep an opaque reference for expressions outside the pure subset.
                                Add(obj.Id, "control-source", source, columns);
                            }
                        } else Add(obj.Id, "control-source", source, columns);
                    }
                    if (node.RowSource != null) Add(obj.Id, "row-source", node.RowSource);
                }
            }
            foreach (AccessRelationship relationship in _document.Relationships) foreach (AccessRelationshipField field in relationship.Fields) {
                dependencies.Add(new AccessDependency(relationship.Id, "relationship-parent", field.Parent.Name, field.Parent.Id));
                dependencies.Add(new AccessDependency(relationship.Id, "relationship-child", field.Child.Name, field.Child.Id));
            }
            _document.Dependencies = Array.AsReadOnly(dependencies.ToArray());
        }
    }
}
