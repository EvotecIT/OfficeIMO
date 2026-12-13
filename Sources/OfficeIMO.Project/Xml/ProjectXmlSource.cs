using System.Xml.Linq;

namespace OfficeIMO.Project;

/// <summary>Original XML and normalized field snapshots, kept separate from the public semantic model.</summary>
internal sealed class ProjectXmlSource {
    private readonly Dictionary<object, XElement> _elements = new Dictionary<object, XElement>();
    private readonly Dictionary<object, Dictionary<string, string?>> _values = new Dictionary<object, Dictionary<string, string?>>();
    private readonly Dictionary<Type, HashSet<string>> _mappedFields = new Dictionary<Type, HashSet<string>>();
    internal ProjectXmlSource(XDocument xml, byte[]? bytes) { Xml = xml; OriginalBytes = bytes; }
    internal XDocument Xml { get; }
    internal byte[]? OriginalBytes { get; }
    internal int? SaveVersion { get; set; }
    internal string NamespaceName => Xml.Root!.Name.NamespaceName;
    internal bool HasOpaqueStructures { get; set; }
    internal bool Capturing { get; set; }
    internal readonly HashSet<ProjectCalendarException> PartialMirrors = new();
    internal readonly Dictionary<ProjectCalendarException, List<(XElement Row, int Covered)>> RecurrenceMirrors = new();
    internal readonly Dictionary<ProjectCalendarException, XElement> LegacyCalendarMirrors = new Dictionary<ProjectCalendarException, XElement>();
    internal readonly Dictionary<ProjectWorkingInterval, XElement> LegacyWorkingIntervals = new Dictionary<ProjectWorkingInterval, XElement>();
    internal bool CanReplaceRecurrence(ProjectCalendarException exception, ProjectCalendarPattern next, out int retain) {
        retain = 0;
        if (Element(exception) is not XElement source) return true;
        if (exception.Pattern == null || LegacyCalendarMirrors.ContainsKey(exception)) return false;
        if (!exception.PatternReplaced && exception.Owner is ProjectCalendar calendar &&
            calendar.WeekDays.Any(day => day.Day == null && day.FromDate is DateTime date &&
                date.Date >= exception.Pattern.Start && date.Date <= exception.Pattern.End && exception.Pattern.Matches(date)))
            return false;
        // Project duplicates occurrences into legacy date rows. Remove only fully
        // recognized rows, never vendor extensions or a partially matched mirror set.
        bool Plain(XElement node) => node.DescendantsAndSelf().All(e =>
            e.Name.Namespace == source.Name.Namespace && !e.HasAttributes &&
            e.Nodes().All(n => n is XElement or XText) &&
            e.Name.LocalName is "Exception" or "WeekDay" or "DayType" or "DayWorking" or "TimePeriod" or
                "FromDate" or "ToDate" or "WorkingTimes" or "WorkingTime" or "FromTime" or "ToTime" or
                "EnteredByOccurrences" or "Occurrences" or "Name" or "Type" or "Period" or "DaysOfWeek" or
                "MonthDay" or "Month" or "MonthPosition" or "MonthItem");
        if (!Plain(source)) return false;
        // The XML writer removes the previous selectors. Never discard an unused selector.
        if (!int.TryParse(source.Element(source.Name.Namespace + "Type")?.Value, out int type)) return false;
        if (source.Elements().Any(e => e.Name.LocalName switch {
            "DaysOfWeek" => type != 6,
            "MonthDay" => type is not (2 or 4),
            "MonthPosition" or "MonthItem" => type is not (3 or 5),
            "Month" => type is not (2 or 3),
            "Period" => type is 2 or 3,
            _ => false
        })) return false;
        if (!RecurrenceMirrors.TryGetValue(exception, out var rows)) return true;
        if (PartialMirrors.Contains(exception)) return false;
        if (rows.All(row => Plain(row.Row))) return true;

        // Keep annotated legacy rows only as a complete prefix, with identical dates and hours.
        var prior = exception.Pattern;
        if (exception.IsRotationEdited || next.Start != prior.Start || next.Type != prior.Type ||
            next.Period != prior.Period || next.Mask != prior.Mask || next.Month != prior.Month ||
            next.Day != prior.Day || next.Position != prior.Position || next.Item != prior.Item) return false;
        int last = rows.FindIndex(row => row.Covered == next.Count);
        if (last < 0 || !rows.Skip(last + 1).All(row => Plain(row.Row))) return false;
        retain = last + 1;
        return true;
    }

    internal IEnumerable<KeyValuePair<object, XElement>> Elements => _elements;
    internal void Attach(object model, XElement element) => _elements.Add(model, element);
    internal XElement? Element(object model) => _elements.TryGetValue(model, out var element) ? element : null;
    internal XElement CloneOrCreate(object model, string name) => !Capturing && Element(model) is XElement original ? CloneForWrite(original) : new XElement(XName.Get(name, NamespaceName));

    private static XElement CloneForWrite(XElement original) {
        string[] repeated = original.Name.LocalName switch {
            "Task" => new[] { "PredecessorLink", "ExtendedAttribute", "Baseline", "TimephasedData" },
            "Resource" or "Assignment" => new[] { "ExtendedAttribute", "Baseline", "TimephasedData" },
            "Baseline" => new[] { "TimephasedData" },
            "WorkWeek" => new[] { "WeekDay" },
            _ => Array.Empty<string>()
        };
        var clone = new XElement(original.Name, original.Attributes());
        foreach (var node in original.Nodes()) {
            if (node is not XElement child || child.Name.Namespace != original.Name.Namespace) { clone.Add(node); continue; }
            if (repeated.Contains(child.Name.LocalName)) {
                clone.Add(new XElement(child.Name));
                continue;
            }
            string? entry = (original.Name.LocalName, child.Name.LocalName) switch {
                ("Project", "Tasks") => "Task",
                ("Project", "Resources") => "Resource",
                ("Project", "Assignments") => "Assignment",
                ("Project", "Calendars") => "Calendar",
                ("Project", "ExtendedAttributes") => "ExtendedAttribute",
                ("Calendar", "WeekDays") => "WeekDay",
                ("Calendar", "Exceptions") => "Exception",
                ("Calendar", "WorkWeeks") => "WorkWeek",
                ("WorkWeek", "WeekDays") => "WeekDay",
                ("WeekDay", "WorkingTimes") or ("Exception", "WorkingTimes") => "WorkingTime",
                ("ExtendedAttribute", "ValueList") => "Value",
                _ => null
            };
            if (entry == null) { clone.Add(child); continue; }
            var container = new XElement(child.Name, child.Attributes());
            foreach (var member in child.Nodes()) {
                if (member is XElement element && element.Name == child.Name.Namespace + entry) {
                    container.Add(new XElement(element.Name));
                } else container.Add(member);
            }
            clone.Add(container);
        }
        return clone;
    }
    internal void Snapshot(object model, string field, string? value) {
        if (!_mappedFields.TryGetValue(model.GetType(), out var mapped)) { mapped = new HashSet<string>(StringComparer.Ordinal); _mappedFields.Add(model.GetType(), mapped); }
        mapped.Add(field);
        // Most task/resource fields are absent. Their semantic snapshot is null; retain
        // that fact through source membership instead of allocating a dictionary entry
        // for every absent scalar on every entity.
        if (value == null) return;
        if (!_values.TryGetValue(model, out var fields)) { fields = new Dictionary<string, string?>(StringComparer.Ordinal); _values.Add(model, fields); }
        fields[field] = value;
    }
    /// <summary>Marks source text that was kept but not read as changed, so the next write replaces it. Returns false when there is none.</summary>
    internal bool DiscardUnread(object model, string field) {
        if (Element(model) is not XElement element || element.Element(element.Name.Namespace + field) == null) return false;
        if (_values.TryGetValue(model, out var fields) && fields.ContainsKey(field)) return false;
        Snapshot(model, field, "");
        return true;
    }
    internal bool Unchanged(object model, string field, string? value) {
        if (!_elements.ContainsKey(model)) return false;
        string? original = null;
        if (_values.TryGetValue(model, out var fields)) fields.TryGetValue(field, out original);
        return string.Equals(original, value, StringComparison.Ordinal);
    }
    internal IEnumerable<string> MappedFields(object model) => _mappedFields.TryGetValue(model.GetType(), out var fields) ? fields : Enumerable.Empty<string>();
}
