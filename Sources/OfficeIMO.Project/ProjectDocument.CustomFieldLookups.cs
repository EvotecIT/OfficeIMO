using System.Globalization;

namespace OfficeIMO.Project;

public sealed partial class ProjectDocument {
    /// <summary>Adds a task Text field with a restricted flat lookup table. Use GetLookupTable to add choices.</summary>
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
            var table = OutlineCodes.Add();
            table.Guid = System.Guid.NewGuid().ToString("D").ToUpperInvariant();
            table.LeafOnly = false;
            table.AllLevelsRequired = false;
            table.OnlyTableValuesAllowed = true;
            var mask = table.Masks.Add();
            mask.Type = 3;
            mask.Level = 1;
            mask.Length = 0;
            mask.Separator = ".";
            var field = CustomFields.Add();
            field.FieldId = id;
            field.FieldName = identity.Name;
            field.Guid = ProjectCustomFieldIdentity.BuiltInGuid(identity.Id).ToString("D").ToUpperInvariant();
            field.Alias = alias;
            field.LookupTableGuid = table.Guid;
            return field;
        }
    }

    /// <summary>Returns a field's shared lookup table selected by Ltuid; null means the field uses no shared table.</summary>
    internal ProjectOutlineCodeDefinition? GetCustomFieldLookupTable(ProjectCustomFieldDefinition definition) {
        EnsureNotDisposed();
        ArgumentNullException.ThrowIfNull(definition);
        CheckMember(definition);
        if (!CustomFields.Contains(definition)) throw new ArgumentException("The definition must belong to this document.", nameof(definition));
        if (definition.LookupTableGuid == null) return null;
        var matches = OutlineCodes.Where(t => ProjectOutlineCodeIndex.SameGuid(t.Guid, definition.LookupTableGuid)).ToArray();
        if (matches.Length != 1) throw new InvalidDataException("The field must reference exactly one shared lookup table.");
        return matches[0];
    }

    /// <summary>Sets a task or resource field using the lexical value of its definition.
    /// Clears any previous lookup identity. Restricted fields require a lookup entry.</summary>
    public void SetCustomFieldValue(ProjectEntity entity, ProjectCustomFieldDefinition definition, string value) {
        ArgumentNullException.ThrowIfNull(value);
        ArgumentNullException.ThrowIfNull(definition);
        if (definition.RestrictValues == true || GetCustomFieldLookupTable(definition)?.OnlyTableValuesAllowed == true)
            throw new InvalidOperationException("Select an entry with SetCustomFieldLookupValue for a restricted field.");
        AssignCustomField(entity, definition, value, null, null);
    }

    /// <summary>Assigns a flat shared lookup entry to a scalar task or resource field, retaining its value and identity.</summary>
    public void SetCustomFieldLookupValue(ProjectEntity entity, ProjectCustomFieldDefinition definition, ProjectOutlineCodeLookupValue lookup) {
        ArgumentNullException.ThrowIfNull(lookup);
        CheckMember(lookup);
        var table = GetCustomFieldLookupTable(definition);
        if (table == null || !table.Values.Contains(lookup)) throw new ArgumentException("The entry must belong to the field's shared lookup table.", nameof(lookup));
        if (lookup.ParentValueId > 0) throw new NotSupportedException("Scalar custom fields support flat shared lookup values.");
        _ = new ProjectOutlineCodeIndex(table);
        if (lookup.Value == null) throw new InvalidDataException("A scalar lookup entry requires a value.");
        AssignCustomField(entity, definition, lookup.Value, lookup.ValueId!.Value.ToString(CultureInfo.InvariantCulture), lookup.Guid);
    }

    /// <summary>Assigns an inline lookup entry to a scalar task or resource field, retaining its value and identity.</summary>
    public void SetCustomFieldLookupValue(ProjectEntity entity, ProjectCustomFieldDefinition definition, ProjectLookupValue lookup) {
        ArgumentNullException.ThrowIfNull(definition);
        ArgumentNullException.ThrowIfNull(lookup);
        CheckMember(lookup);
        if (!definition.LookupValues.Contains(lookup))
            throw new ArgumentException("The entry must belong to the field's inline lookup list.", nameof(lookup));
        if (definition.LookupTableGuid != null)
            throw new InvalidOperationException("This field uses a shared lookup table. Select an entry from GetLookupTable instead of its legacy inline list.");
        if (lookup.Value == null || !lookup.Id.HasValue || definition.LookupValues.Count(v => v.Id == lookup.Id) != 1 ||
            lookup.Guid != null && definition.LookupValues.Count(v => string.Equals(v.Guid, lookup.Guid, StringComparison.OrdinalIgnoreCase)) != 1)
            throw new InvalidOperationException("A lookup assignment requires a value and a unique entry identity.");
        AssignCustomField(entity, definition, lookup.Value, lookup.Id.Value.ToString(CultureInfo.InvariantCulture), lookup.Guid);
    }

    private void AssignCustomField(ProjectEntity entity, ProjectCustomFieldDefinition definition, string text, string? lookupId, string? lookupGuid) {
        EnsureMutable();
        ArgumentNullException.ThrowIfNull(entity);
        CheckMember(entity);
        CheckMember(definition);
        if (!CustomFields.Contains(definition)) throw new ArgumentException("The definition must belong to this document.", nameof(definition));
        if (!string.IsNullOrWhiteSpace(definition.Formula)) throw new InvalidOperationException("A formula-owned field cannot be assigned a value.");
        var catalog = entity is ProjectTask ? ProjectCustomFieldIdentity.TaskFields : entity is ProjectResource ? ProjectCustomFieldIdentity.ResourceFields : null;
        if (catalog == null || !uint.TryParse(definition.FieldId, NumberStyles.Integer, CultureInfo.InvariantCulture, out uint id) ||
            catalog.SingleOrDefault(f => f.Id == id) is not ProjectCustomFieldIdentity identity)
            throw new ArgumentException("The field identity does not belong to the selected entity kind.", nameof(definition));
        _ = ProjectCustomFieldCalculator.Parse(identity, text);
        var fields = entity is ProjectTask task ? task.CustomFields : ((ProjectResource)entity).CustomFields;
        var existing = fields.SingleOrDefault(f => ProjectCustomFieldIdentity.SameId(f.FieldId, definition.FieldId));
        using (BeginUpdate()) {
            var value = existing ?? fields.Add();
            value.FieldId = definition.FieldId;
            value.Value = text;
            value.ValueId = lookupId;
            value.ValueGuid = lookupGuid;
        }
    }
}
