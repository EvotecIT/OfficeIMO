namespace OfficeIMO.Project;

internal static partial class ProjectModelSnapshot {
    // Native custom values are independently keyed fields. Removing one must not turn
    // every following value into an edit of the previous field.
    internal static string NativeCustomPath(string prefix, ProjectCustomFieldValue value, int index) =>
        uint.TryParse(value.FieldId, System.Globalization.NumberStyles.None, System.Globalization.CultureInfo.InvariantCulture, out uint id)
            ? FormattableString.Invariant($"{prefix}[FieldId={id}]") : prefix + "[" + index + "]";

    internal static Dictionary<string, object?> Capture(ProjectDocument document, CancellationToken token,
        ProjectComparisonIndex? comparison = null, bool native = false) {
        var values = new ProjectModelValues();
        comparison?.Register("/Project", document);
        comparison?.Register("/Settings", document.Settings);
        void Put(string name, object? value) => values["/Project/" + name] = value;
        Put("Name", document.Name); Put("Title", document.Properties.Title); Put("Subject", document.Properties.Subject); Put("Author", document.Properties.Author);
        Put("Manager", document.Properties.Manager); Put("Company", document.Properties.Company); Put("Guid", document.Guid);
        Fields(document.Settings, "/Settings", values);
        string Entity(ProjectEntity entity, string kind) {
            token.ThrowIfCancellationRequested(); string path = "/" + kind + "[UID=" + entity.Uid + "]";
            comparison?.Register(path, entity);
            values[path + "/Uid"] = entity.Uid; values[path + "/Guid"] = entity.Guid;
            if (entity is ProjectNamedEntity named) values[path + "/Name"] = named.Name;
            return path;
        }
        void Items<T>(IEnumerable<T> items, string path, Action<T, string, ProjectModelValues> visitor) {
            int index = 0;
            foreach (var item in items) {
                token.ThrowIfCancellationRequested();
                string key = native && item is ProjectCustomFieldValue custom ? NativeCustomPath(path, custom, index)
                    : comparison == null ? path + "[" + index + "]" : comparison.Item(path, item!, index);
                visitor(item, key, values);
                index++;
            }
            if (comparison != null) return;
            values[path + "/Count"] = index == 0 ? null : (object)index;
        }
        void Rich(ProjectCollection<ProjectBaseline> baselines, ProjectCollection<ProjectCustomFieldValue> fields,
            ProjectCollection<ProjectTimephasedValue> timephased, string path) {
            Items(baselines, path + "/Baseline", (item, key, output) => {
                Fields(item, key, output); Items(item.TimephasedData, key + "/Timephased", Fields);
            });
            Items(fields, path + "/Custom", Fields); Items(timephased, path + "/Timephased", Fields);
        }
        void Days(IEnumerable<ProjectWeekDay> days, string path) => Items(days, path + "/Day", (item, key, output) => {
            Fields(item, key, output); Items(item.WorkingTimes, key + "/Time", Fields);
        });
        int position = 0;
        foreach (var task in document.AllTasks) {
            string path = Entity(task, "Task"); Fields(task, path, values);
            if (comparison != null) comparison.Note(task, path, values);
            values[path + "/Parent"] = task.Parent?.Uid; values[path + "/Position"] = position++; values[path + "/IsSummary"] = task.IsSummary;
            Rich(task.Baselines, task.CustomFields, task.TimephasedData, path);
            Items(task.OutlineCodes, path + "/OutlineCode", Fields);
        }
        foreach (var resource in document.Resources) {
            string path = Entity(resource, "Resource"); Fields(resource, path, values); comparison?.Note(resource, path, values); Rich(resource.Baselines, resource.CustomFields, resource.TimephasedData, path);
            Items(resource.AvailabilityPeriods, path + "/Availability", Fields); Items(resource.Rates, path + "/Rate", Fields);
            Items(resource.OutlineCodes, path + "/OutlineCode", Fields);
        }
        foreach (var assignment in document.Assignments) {
            string path = Entity(assignment, "Assignment"); Fields(assignment, path, values); comparison?.Note(assignment, path, values);
            values[path + "/Task"] = assignment.Task?.Uid ?? assignment.SourceTaskUid; values[path + "/Resource"] = assignment.Resource?.Uid ?? assignment.SourceResourceUid;
            Rich(assignment.Baselines, assignment.CustomFields, assignment.TimephasedData, path);
        }
        foreach (var calendar in document.Calendars) {
            string path = Entity(calendar, "Calendar"); Fields(calendar, path, values); values[path + "/BaseCalendar"] = calendar.BaseCalendar?.Uid ?? calendar.SourceBaseCalendarUid;
            Days(calendar.WeekDays, path);
            Items(calendar.Exceptions, path + "/Exception", (item, key, output) => { Fields(item, key, output); Items(item.WorkingTimes, key + "/Time", Fields); });
            Items(calendar.WorkWeeks, path + "/Week", (item, key, output) => { Fields(item, key, output); Days(item.WeekDays, key); });
        }
        Items(document.Dependencies, "/Dependency", (item, key, output) => {
            Fields(item, key, output); output[key + "/Predecessor"] = item.Predecessor?.Uid ?? item.SourcePredecessorUid; output[key + "/Successor"] = item.Successor.Uid;
        });
        Items(document.CustomFields, "/Definition", (item, key, output) => { Fields(item, key, output); Items(item.InlineLookup.Values, key + "/Lookup", Fields); });
        Items(document.LookupTables, "/LookupTable", (item, key, output) => {
            Fields(item, key, output); Items(item.Masks, key + "/Mask", Fields); Items(item.Values, key + "/Value", Fields);
        });
        return values;
    }
}
