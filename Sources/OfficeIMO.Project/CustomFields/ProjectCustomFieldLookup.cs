using System.Globalization;

namespace OfficeIMO.Project;

/// <summary>Resolves the text of a stored scalar value, checking it against the field's lookup table.</summary>
internal static class ProjectCustomFieldLookup {
    internal static string? Text(ProjectDocument document, ProjectCustomFieldDefinition? definition, ProjectCustomFieldValue? stored) {
        string? text = stored?.Value;
        var table = definition == null ? null : document.ResolveLookupTable(definition);
        if (stored != null && (stored.ValueId != null || stored.ValueGuid != null)) {
            var matches = table?.Values.Where(v => (stored.ValueId == null || v.Id?.ToString(CultureInfo.InvariantCulture) == stored.ValueId) &&
                (stored.ValueGuid == null || v.Guid == stored.ValueGuid)).Take(2).ToArray();
            if (matches == null || matches.Length != 1) throw new InvalidDataException("The lookup reference has no unique modeled entry.");
            if ((matches[0].ParentId ?? 0) != 0) throw new NotSupportedException("Scalar custom fields support flat lookup values.");
            string? resolved = matches[0].Value;
            if (text != null && text != resolved) throw new InvalidDataException("The stored custom value disagrees with its lookup reference.");
            text = resolved;
        }
        bool restricted = definition?.RestrictValues == true || table?.OnlyTableValuesAllowed == true;
        if (restricted && (text == null || table?.Values.Any(v => v.Value == text) != true))
            throw new InvalidDataException("The custom value is outside its restricted lookup list.");
        return text;
    }
}
