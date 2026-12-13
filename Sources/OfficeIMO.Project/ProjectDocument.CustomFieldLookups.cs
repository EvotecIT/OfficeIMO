using System.Globalization;

namespace OfficeIMO.Project;

public sealed partial class ProjectDocument {
    /// <summary>Adds a task Text field with a new flat lookup table that restricts its values. Add choices through the field's LookupTable.</summary>
    public ProjectCustomFieldDefinition AddTaskTextLookup(int number, string? alias = null) {
        EnsureMutable();
        var identity = ProjectCustomFieldIdentity.TaskFields.SingleOrDefault(f => f.Kind == "Text" && f.Number == number)
            ?? throw new ArgumentOutOfRangeException(nameof(number));
        if (alias != null && string.IsNullOrWhiteSpace(alias)) throw new ArgumentException("Supply a label or omit the alias.", nameof(alias));
        string id = identity.Id.ToString(CultureInfo.InvariantCulture);
        if (CustomFields.Any(f => ProjectCustomFieldIdentity.SameId(f.FieldId, id)) ||
            AllTasks.Any(t => t.CustomFields.Any(v => ProjectCustomFieldIdentity.SameId(v.FieldId, id))))
            throw new InvalidOperationException(identity.Name + " is already in use.");
        using (BeginUpdate()) {
            var table = LookupTables.Add();
            table.Guid = System.Guid.NewGuid();
            table.LeafOnly = false;
            table.AllLevelsRequired = false;
            table.OnlyTableValuesAllowed = true;
            var mask = table.Masks.Add();
            mask.Type = ProjectLookupMaskType.Characters;
            mask.Level = 1;
            mask.Length = 0;
            mask.Separator = ".";
            var field = CustomFields.Add();
            field.FieldId = id;
            field.FieldName = identity.Name;
            field.Guid = ProjectCustomFieldIdentity.BuiltInGuid(identity.Id);
            field.Alias = alias;
            field.LookupTable = table;
            return field;
        }
    }

    /// <summary>Finds the field's table. The problem explains a reference that does not lead to exactly one table.</summary>
    internal ProjectLookupTable? FindLookupTable(ProjectCustomFieldDefinition definition, out string? problem) {
        problem = null;
        if (definition.NamedByTable != null) return definition.NamedByTable;
        if (definition.LookupTableGuid is Guid guid) {
            var matches = LookupTables.Where(t => t.Guid == guid).Take(2).ToArray();
            if (matches.Length == 1) return matches[0];
            problem = "The field must reference exactly one shared lookup table.";
            return null;
        }
        if (definition.InlineLookup.Values.Count != 0) return definition.InlineLookup;
        if (definition.FieldId == null) return null;
        var named = LookupTables.Where(t => ProjectCustomFieldIdentity.SameId(t.FieldId, definition.FieldId)).Take(2).ToArray();
        if (named.Length == 2) problem = "The outline-code field must reference exactly one lookup table.";
        return named.Length == 1 ? named[0] : null;
    }

    internal ProjectLookupTable? ResolveLookupTable(ProjectCustomFieldDefinition definition) {
        CheckField(definition);
        var table = FindLookupTable(definition, out string? problem);
        return problem == null ? table : throw new InvalidDataException(problem);
    }

    private void CheckField(ProjectCustomFieldDefinition definition) {
        EnsureNotDisposed();
        ArgumentNullException.ThrowIfNull(definition);
        if (definition.NamedByTable is ProjectLookupTable table) {
            CheckMember(table);
            if (!ProjectCustomFieldIdentity.SameId(definition.FieldId, table.FieldId))
                throw new ArgumentException("The lookup table now names another field. Read the table's Field again.", nameof(definition));
            return;
        }
        CheckMember(definition);
        if (!CustomFields.Contains(definition)) throw new ArgumentException("The definition must belong to this document.", nameof(definition));
    }

    /// <summary>Returns the text a task, resource or assignment stores for a custom field or outline code, or null when it has no value.</summary>
    /// <remarks>Lookup selections are resolved to their text; outline codes include every level and its separators. Formulas are not calculated.
    /// Stored text is returned as it is; <see cref="Validate"/> reports text that its lookup table does not allow.</remarks>
    /// <exception cref="InvalidDataException">The value selects an entry that its lookup table does not have.</exception>
    public string? GetCustomFieldValue(ProjectEntity entity, ProjectCustomFieldDefinition definition) {
        CheckField(definition);
        var fields = FieldValues(entity, definition, out bool outline);
        var stored = fields.SingleOrDefault(f => ProjectCustomFieldIdentity.SameId(f.FieldId, definition.FieldId));
        if (stored == null) return null;
        if (!outline) return stored.Value ?? ProjectCustomFieldLookup.Text(this, definition, stored);
        var index = new ProjectLookupTableIndex(RequireOutlineTable(definition));
        return index.Text(index.Resolve(stored), true);
    }

    /// <summary>Stores a custom-field or outline-code value for a task or resource.</summary>
    /// <remarks>Text that matches an entry of the field's lookup table selects that entry. Other text is rejected when the field accepts only table values.
    /// Write the full text with separators for an outline code.</remarks>
    public void SetCustomFieldValue(ProjectEntity entity, ProjectCustomFieldDefinition definition, string value) {
        ArgumentNullException.ThrowIfNull(value);
        CheckField(definition);
        _ = FieldValues(entity, definition, out bool outline);
        var table = outline ? RequireOutlineTable(definition) : ResolveLookupTable(definition);
        if (table != null) {
            var index = outline ? new ProjectLookupTableIndex(table) : null;
            var matches = table.Values.Where(v => (index == null ? (v.ParentId ?? 0) == 0 ? v.Value : null : index.Text(v, false)) == value).Take(2).ToArray();
            if (matches.Length == 1 && (outline || matches[0].Id.HasValue)) { SetCustomFieldValue(entity, definition, matches[0]); return; }
            if (outline || definition.RestrictValues == true || table.OnlyTableValuesAllowed == true)
                throw new ArgumentException("The field accepts only values from its lookup table, and \"" + value + "\" does not identify one entry.", nameof(value));
        } else if (definition.RestrictValues == true)
            throw new InvalidOperationException("The field accepts only lookup values but has no lookup table.");
        StoreScalar(entity, definition, value, null);
    }

    /// <summary>Selects an entry of the field's lookup table for a task or resource.</summary>
    public void SetCustomFieldValue(ProjectEntity entity, ProjectCustomFieldDefinition definition, ProjectLookupValue value) {
        EnsureMutable();
        ArgumentNullException.ThrowIfNull(value);
        CheckField(definition);
        var fields = FieldValues(entity, definition, out bool outline);
        var table = outline ? RequireOutlineTable(definition) : ResolveLookupTable(definition);
        if (table == null || value.Document != this || !value.Attached || !table.Values.Contains(value))
            throw new ArgumentException("The entry must belong to the field's lookup table.", nameof(value));
        if (!outline) {
            if (value.ParentId > 0) throw new NotSupportedException("Only outline-code fields support nested lookup entries.");
            if (!table.IsInline) _ = new ProjectLookupTableIndex(table);
            else if (!value.Id.HasValue || table.Values.Count(v => v.Id == value.Id) != 1 ||
                value.Guid.HasValue && table.Values.Count(v => v.Guid == value.Guid) != 1)
                throw new InvalidOperationException("A lookup selection requires an entry with a unique ID.");
            if (value.Value == null) throw new InvalidDataException("The lookup entry has no value.");
            StoreScalar(entity, definition, value.Value, value);
            return;
        }
        _ = new ProjectLookupTableIndex(table).Text(value, true);
        var existing = fields.SingleOrDefault(v => ProjectCustomFieldIdentity.SameId(v.FieldId, definition.FieldId));
        using (BeginUpdate()) {
            var selected = existing ?? fields.Add(); selected.FieldId = definition.FieldId;
            selected.Value = null; selected.DurationFormat = null;
            selected.ValueId = value.Id!.Value.ToString(CultureInfo.InvariantCulture); ReplaceValueGuid(selected, value.Guid);
        }
    }

    private void StoreScalar(ProjectEntity entity, ProjectCustomFieldDefinition definition, string text, ProjectLookupValue? lookup) {
        EnsureMutable();
        if (!string.IsNullOrWhiteSpace(definition.Formula)) throw new InvalidOperationException("The field is calculated by a formula and cannot be assigned a value.");
        var catalog = entity is ProjectTask ? ProjectCustomFieldIdentity.TaskFields : entity is ProjectResource ? ProjectCustomFieldIdentity.ResourceFields : null;
        if (catalog == null || !uint.TryParse(definition.FieldId, NumberStyles.Integer, CultureInfo.InvariantCulture, out uint id) ||
            catalog.SingleOrDefault(f => f.Id == id) is not ProjectCustomFieldIdentity identity)
            throw new ArgumentException("The field does not belong to this kind of entity.", nameof(definition));
        _ = ProjectCustomFieldCalculator.Parse(identity, text);
        var fields = FieldValues(entity, definition, out _);
        var existing = fields.SingleOrDefault(f => ProjectCustomFieldIdentity.SameId(f.FieldId, definition.FieldId));
        using (BeginUpdate()) {
            var value = existing ?? fields.Add();
            value.FieldId = definition.FieldId;
            value.Value = text;
            value.ValueId = lookup?.Id?.ToString(CultureInfo.InvariantCulture);
            ReplaceValueGuid(value, lookup?.Guid);
        }
    }

    private void ReplaceValueGuid(ProjectCustomFieldValue value, Guid? guid) {
        value.ValueGuid = guid;
        // A malformed GUID reads as null, so writing null would look unchanged and keep the old text.
        if (guid == null && Source?.DiscardUnread(value, "ValueGUID") == true) Touch(false);
    }

    private ProjectCollection<ProjectCustomFieldValue> FieldValues(ProjectEntity entity, ProjectCustomFieldDefinition definition, out bool outline) {
        ArgumentNullException.ThrowIfNull(entity);
        CheckMember(entity);
        outline = IsOutlineField(definition.FieldId, entity);
        if (!outline && (IsOutlineField(definition.FieldId, TaskOutlineFields) || IsOutlineField(definition.FieldId, ResourceOutlineFields)))
            throw new ArgumentException("The outline-code field does not belong to this kind of entity.", nameof(definition));
        return entity switch {
            ProjectTask task => outline ? task.OutlineCodes : task.CustomFields,
            ProjectResource resource => outline ? resource.OutlineCodes : resource.CustomFields,
            ProjectAssignment assignment => assignment.CustomFields,
            _ => throw new ArgumentException("Custom fields belong to tasks, resources and assignments.", nameof(entity))
        };
    }

    private const uint TaskOutlineFields = 188744096, ResourceOutlineFields = 205521174;
    private static bool IsOutlineField(string? fieldId, ProjectEntity entity) =>
        entity is ProjectTask ? IsOutlineField(fieldId, TaskOutlineFields) : entity is ProjectResource && IsOutlineField(fieldId, ResourceOutlineFields);
    private static bool IsOutlineField(string? fieldId, uint first) {
        return uint.TryParse(fieldId, NumberStyles.None, CultureInfo.InvariantCulture, out uint id) &&
            id >= first && id <= first + 18 && (id - first) % 2 == 0;
    }

    private ProjectLookupTable RequireOutlineTable(ProjectCustomFieldDefinition definition) =>
        ResolveLookupTable(definition) ?? throw new InvalidDataException("The outline-code field must reference exactly one lookup table.");

    private ProjectLookupTable FindOutlineTable(string fieldId) {
        var definition = CustomFields.FirstOrDefault(f => ProjectCustomFieldIdentity.SameId(f.FieldId, fieldId))
            ?? LookupTables.FirstOrDefault(t => ProjectCustomFieldIdentity.SameId(t.FieldId, fieldId))?.Field;
        if (definition?.NamedByTable != null && LookupTables.Count(t => ProjectCustomFieldIdentity.SameId(t.FieldId, fieldId)) != 1) definition = null;
        return definition == null ? throw new InvalidDataException("The outline-code field must reference exactly one lookup table.") : RequireOutlineTable(definition);
    }
}
