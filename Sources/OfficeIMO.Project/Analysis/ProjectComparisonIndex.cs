using System.Globalization;

namespace OfficeIMO.Project;

/// <summary>Stable paths for related project revisions. Native writers keep their original positional paths.</summary>
internal sealed class ProjectComparisonIndex {
    internal readonly Dictionary<string, object> Owners = new(StringComparer.Ordinal);
    internal readonly Dictionary<string, object?> Values;

    internal ProjectComparisonIndex(ProjectDocument document, CancellationToken token) {
        token.ThrowIfCancellationRequested();
        document.EnsureNotDisposed();
        if (document.HasActiveUpdate || document.HasPendingReferences)
            throw new InvalidOperationException("Finish updates and resolve references before comparing revisions.");
        Values = ProjectModelSnapshot.Capture(document, token, this);
        foreach (var pair in Owners) {
            token.ThrowIfCancellationRequested();
            Values.Add(pair.Key + "/Exists", true);
            if (pair.Value is ProjectTask { Subproject: { } link }) {
                Values[pair.Key + "/Subproject/Name"] = link.Name;
                Values[pair.Key + "/Subproject/IsReadOnly"] = link.IsReadOnly;
            }
            // MSPDI emits -1 for a base calendar without a parent.
            if (pair.Value is ProjectCalendar { IsBaseCalendar: true, BaseCalendar: null, SourceBaseCalendarUid: -1 })
                Values.Remove(pair.Key + "/BaseCalendar");
        }
    }

    internal void Register(string path, object owner) {
        if (Owners.ContainsKey(path)) throw new InvalidDataException("Ambiguous comparison identity at " + path);
        Owners.Add(path, owner);
    }

    internal string Item(string path, object item, int position) {
        string key = item switch {
            ProjectBaseline baseline => "Number=" + (baseline.Number ?? 0).ToString(CultureInfo.InvariantCulture),
            ProjectCustomFieldDefinition field when field.FieldId != null => Field(field.FieldId),
            ProjectCustomFieldValue value when value.FieldId != null => Field(value.FieldId),
            ProjectDependency link => FormattableString.Invariant($"From={link.Predecessor?.Uid ?? link.SourcePredecessorUid},To={link.Successor.Uid}") +
                (link.CrossProject == true ? ",External" : "") + (link.CrossProjectName == null ? "" : ",Source=" + Escape(link.CrossProjectName)),
            ProjectLookupValue lookup when lookup.Id.HasValue => "Id=" + lookup.Id.Value.ToString(CultureInfo.InvariantCulture),
            ProjectWeekDay day when day.Day.HasValue && !day.FromDate.HasValue => "Day=" + day.Day.Value,
            _ => position.ToString(CultureInfo.InvariantCulture)
        };
        string result = path + "[" + key + "]";
        Register(result, item);
        return result;
    }

    private static string Field(string id) => "FieldId=" + Escape(ProjectCustomFieldIdentity.NormalizeId(id));
    private static string Escape(string value) => value.Replace("%", "%25").Replace("/", "%2F").Replace("[", "%5B").Replace("]", "%5D");

    internal void Note(IProjectNoteOwner task, string path, ProjectModelValues values) {
        // The native writer uses an edit counter. Independent revisions need content identity.
        values[path + "/Notes"] = task.Notes;
        if (task.Note.Native != null && task.Notes == task.Note.Native.Text) {
            using var hash = System.Security.Cryptography.SHA256.Create();
            var source = task.Note.Native.CopySource();
            int length = source.Length;
            while (length > 0 && source[length - 1] == 0) length--;
            values[path + "/RichNotesHash"] = Convert.ToBase64String(hash.ComputeHash(source, 0, length));
        }
    }

    internal object? Value(string path) => Values.TryGetValue(path, out var value) ? value : null;

    internal IEnumerable<ProjectChange> ChangesTo(ProjectComparisonIndex other, CancellationToken token) {
        foreach (var path in Values.Keys.Union(other.Values.Keys, StringComparer.Ordinal).OrderBy(k => k, StringComparer.Ordinal)) {
            token.ThrowIfCancellationRequested();
            object? previous = Value(path), next = other.Value(path);
            if (!Equals(previous, next)) yield return new ProjectChange(path, previous, next);
        }
    }
}
