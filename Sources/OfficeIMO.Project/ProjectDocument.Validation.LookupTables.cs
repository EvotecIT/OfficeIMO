namespace OfficeIMO.Project;

public sealed partial class ProjectDocument {
    private void CheckLookupTables(Finding add, CancellationToken token) {
        var guids = new HashSet<Guid>();
        var indexes = new Dictionary<ProjectLookupTable, ProjectLookupTableIndex>();
        var scalarFields = new Dictionary<string, ProjectCustomFieldDefinition>(StringComparer.Ordinal);
        void Index(ProjectLookupTable table, string path) {
            try { indexes.Add(table, new ProjectLookupTableIndex(table, token)); }
            catch (InvalidDataException exception) { add("PROJECT_OUTLINE_HIERARCHY", exception.Message, path); }
        }
        foreach (var table in LookupTables) {
            token.ThrowIfCancellationRequested();
            if (table.Guid is Guid guid && !guids.Add(guid))
                add("PROJECT_OUTLINE_IDENTITY", "Lookup table GUIDs must be unique.", "/LookupTables");
            Index(table, "/LookupTables");
        }
        foreach (var definition in CustomFields) {
            token.ThrowIfCancellationRequested();
            string id = ProjectCustomFieldIdentity.NormalizeId(definition.FieldId ?? "");
            if (definition.LookupTableGuid != null) {
                try { _ = ResolveLookupTable(definition); }
                catch (InvalidDataException exception) { add("PROJECT_LOOKUP_TABLE_REFERENCE", exception.Message, "/Definition/" + id); }
            }
            else if (definition.InlineLookup.Values.Count != 0 &&
                (IsOutlineField(definition.FieldId, TaskOutlineFields) || IsOutlineField(definition.FieldId, ResourceOutlineFields)))
                Index(definition.InlineLookup, "/Definition/" + id);
            // Duplicate definition identities are diagnosed by the general custom-field validation.
            if (!scalarFields.ContainsKey(id)) scalarFields.Add(id, definition);
        }
        void CheckScalar(ProjectEntity entity, ProjectCollection<ProjectCustomFieldValue> fields) {
            foreach (var selection in fields) {
                token.ThrowIfCancellationRequested();
                scalarFields.TryGetValue(ProjectCustomFieldIdentity.NormalizeId(selection.FieldId ?? ""), out var definition);
                try { _ = ProjectCustomFieldLookup.Text(this, definition, selection); }
                catch (Exception exception) when (exception is InvalidDataException || exception is NotSupportedException) {
                    string kind = entity is ProjectTask ? "Task" : entity is ProjectResource ? "Resource" : "Assignment";
                    string path = "/" + kind + "[UID=" + entity.Uid + "]/ExtendedAttribute";
                    add("PROJECT_LOOKUP_VALUE_REFERENCE", exception.Message, path);
                }
            }
        }
        void Check(ProjectEntity entity, ProjectCollection<ProjectCustomFieldValue> fields) {
            var ids = new HashSet<string>();
            foreach (var selection in fields) {
                token.ThrowIfCancellationRequested();
                string path = "/" + (entity is ProjectTask ? "Task" : "Resource") + "[UID=" + entity.Uid + "]/OutlineCode";
                if (selection.FieldId == null || !ids.Add(ProjectCustomFieldIdentity.NormalizeId(selection.FieldId))) {
                    add("PROJECT_OUTLINE_SELECTION", "Outline-code selections require unique field identities.", path); continue;
                }
                if (selection.Value != null || selection.DurationFormat != null) {
                    add("PROJECT_OUTLINE_SELECTION", "Outline-code selections store value identities, not scalar values or durations.", path); continue;
                }
                try {
                    if (!IsOutlineField(selection.FieldId, entity)) throw new ArgumentException("The outline-code field does not belong to this kind of entity.");
                    var table = FindOutlineTable(selection.FieldId);
                    if (indexes.TryGetValue(table, out var index)) _ = index.Text(index.Resolve(selection), true);
                }
                catch (Exception exception) when (exception is InvalidDataException || exception is ArgumentException || exception is NotSupportedException || exception is InvalidOperationException) {
                    add("PROJECT_OUTLINE_SELECTION", exception.Message, path);
                }
            }
        }
        foreach (var task in AllTasks) { Check(task, task.OutlineCodes); CheckScalar(task, task.CustomFields); }
        foreach (var resource in Resources) { Check(resource, resource.OutlineCodes); CheckScalar(resource, resource.CustomFields); }
        foreach (var assignment in Assignments) CheckScalar(assignment, assignment.CustomFields);
    }
}
