namespace OfficeIMO.Access {
    internal static partial class AccessAudit {
        private static void AddActions(List<AccessAuditProperty> properties, string path, AccessActionMacroInfo definition) {
            // Action names come from the decoder. Arguments can contain arbitrary user content.
            for (int i = 0; i < definition.Actions.Count; i++)
                Add(properties, Indexed(path, i) + ".name", definition.Actions[i].Name);
        }

        private static void AddEmbeddedBinding(AccessDesignerNode node, AccessDesignerEvent? binding, string member,
            string kind, string name, List<AccessAuditProperty> properties, List<AccessAuditReference> references) {
            string path = member + ".embeddedMacro";
            var payloads = node.Properties.Where(p => p.NativeCode == 491).ToArray();
            bool single = binding != null && binding.Kind == AccessEventKind.Click && payloads.Length == 1 &&
                node.Properties.Count(p => p.NativeCode == 126) == 1 &&
                binding.Expression.Equals("[Embedded Macro]", StringComparison.OrdinalIgnoreCase);
            string status = binding == null ? "orphan" : payloads.Length == 0 ? "missing" : !single ? "ambiguous" :
                binding.EmbeddedMacro == null ? "opaque" : "decoded";
            Add(properties, path + ".status", status);
            for (int i = 0; i < payloads.Length; i++)
                Add(properties, Indexed(path + ".payloads", i) + ".sha256", DigestOpaque(payloads[i].Payload));
            if (status == "decoded") AddActions(properties, path + ".actions", binding!.EmbeddedMacro!);
            references.Add(new AccessAuditReference(kind, name, "event-binding", status == "decoded" ? "resolved" : "unresolved",
                "embedded-macro", status == "decoded" ? path : null, null, member));
        }

        private static void AddDataMacros(AccessDocument document, List<AccessAuditObject> objects,
            List<AccessAuditReference> references, CancellationToken cancellationToken) {
            if (document.DataMacros.Count == 0) return;
            var tables = document.Tables.Where(t => t.NativeDefinitionPage.HasValue && !t.IsLinked && !t.IsSystem)
                .ToLookup(t => t.NativeDefinitionPage!.Value);
            foreach (var macro in document.DataMacros) {
                cancellationToken.ThrowIfCancellationRequested();
                string name = macro.CatalogEntry.Name + "." + (macro.Event?.ToString() ?? macro.NativePropertyName);
                var properties = new List<AccessAuditProperty>();
                Add(properties, "definitionSha256", DigestText(macro.Xml));
                bool decoded = macro.Statements != null && macro.Event.HasValue;
                var matches = tables[macro.CatalogEntry.NativeId].Take(2).ToArray();
                var table = matches.Length == 1 && matches[0].Name == macro.CatalogEntry.Name ? matches[0] : null;
                if (decoded) Visit(macro.Statements!, "body");
                objects.Add(new AccessAuditObject("data-macro", name, decoded ? "decoded" : "opaque", properties.ToArray()));

                void Field(string member, string field) {
                    var columns = table?.Columns.Where(c => !c.IsCalculated &&
                        string.Equals(c.Name, field, StringComparison.OrdinalIgnoreCase)).Take(2).ToArray();
                    var target = columns?.Length == 1 ? columns[0] : null;
                    references.Add(new AccessAuditReference("data-macro", name, "macro-field",
                        target == null ? "unresolved" : "resolved", "column", target?.Name, target?.Table.Name, member,
                        target == null ? DigestText(field) : null));
                }

                void Visit(IReadOnlyList<AccessDataMacroStatement> statements, string path) {
                    for (int i = 0; i < statements.Count; i++) {
                        cancellationToken.ThrowIfCancellationRequested();
                        string member = Indexed(path, i);
                        if (statements[i] is AccessDataMacroFieldAssignment assignment)
                            Field(member + ".value", assignment.FieldName);
                        if (statements[i] is AccessDataMacroCondition condition) {
                            Field(member + ".field", condition.FieldName);
                            if (condition is AccessDataMacroFieldComparison pair)
                                Field(member + ".otherField", pair.OtherFieldName);
                            Visit(condition.Statements, member + ".then");
                            Visit(condition.ElseStatements, member + ".else");
                        }
                    }
                }
            }
        }
    }
}
