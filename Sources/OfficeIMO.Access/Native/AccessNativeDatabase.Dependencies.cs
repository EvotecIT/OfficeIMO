namespace OfficeIMO.Access {
    internal sealed partial class AccessNativeDatabase {
        internal void LoadDependencies() {
            List<AccessDependency> dependencies = new List<AccessDependency>();
            AccessNamedObject[] rowSources = _document.Tables.Cast<AccessNamedObject>().Concat(_document.Queries).ToArray();
            void Add(Guid source, string kind, string reference, AccessNamedObject[]? targets = null) {
                AccessNamedObject[] matches = (targets ?? rowSources).Where(x => StringComparer.OrdinalIgnoreCase.Equals(x.Name, reference)).ToArray();
                dependencies.Add(new AccessDependency(source, kind, reference, matches.Length == 1 ? matches[0].Id : (Guid?)null));
            }
            foreach (AccessQueryDefinition query in _document.Queries) foreach (AccessQueryRecord? reference in query.NativeRecords.Where(x => x.Attribute == 5 && x.Name1 != null))
                Add(query.Id, "query-table", reference.Name1!);
            foreach (AccessDesigner? obj in _document.Forms.Concat(_document.Reports)) {
                if (obj.Definition == null) continue;
                string? recordSource = obj.Definition.RecordSource;
                if (recordSource != null) Add(obj.Id, "record-source", recordSource);
                AccessTable[] sources = _document.Tables.Where(x => StringComparer.OrdinalIgnoreCase.Equals(x.Name, recordSource)).ToArray();
                AccessNamedObject[] columns = sources.Length == 1 ? sources[0].Columns.Cast<AccessNamedObject>().ToArray() : Array.Empty<AccessNamedObject>();
                foreach (AccessDesignerNode node in Nodes(obj.Definition)) {
                    if (node.GroupSource != null) Add(obj.Id, "group-source", node.GroupSource, columns);
                    else if (node.ControlSource is string source) {
                        if (source.Length <= 4096 && source.StartsWith("=", StringComparison.Ordinal)) {
                            try {
                                var expression = AccessExpression.Parse(source);
                                foreach (var field in expression.Fields.Union(expression.AggregateFields, StringComparer.OrdinalIgnoreCase))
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
        private static IEnumerable<AccessDesignerNode> Nodes(AccessDesignerNode root) {
            yield return root;
            foreach (AccessDesignerNode child in root.Children) foreach (AccessDesignerNode nested in Nodes(child)) yield return nested;
        }
    }
}
