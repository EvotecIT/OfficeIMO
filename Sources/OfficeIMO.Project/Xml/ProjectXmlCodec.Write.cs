using System.Xml.Linq;

namespace OfficeIMO.Project;

internal static partial class ProjectXmlCodec {
    internal static bool NeedsRemainingDuration(ProjectDocument document, ProjectTask task) =>
        document.Source?.Element(task) == null && task.Duration.HasValue && !task.RemainingDuration.HasValue;

    internal static bool HasProgress(ProjectTask task, HashSet<int> tasksWithAssignmentProgress) =>
        task.ActualStart.HasValue || task.ActualFinish.HasValue || task.ActualDuration?.Value > 0 ||
        task.PercentComplete > 0 || task.PercentWorkComplete > 0 || task.PhysicalPercentComplete > 0 ||
        (task.ActualWork?.Minutes ?? 0) != 0 || (task.ActualCost ?? 0) != 0 ||
        // Stop and Resume bound the completed portion of a task, so either one means work was recorded.
        task.Stop.HasValue || task.Resume.HasValue || HasActualIntervals(task.TimephasedData) ||
        tasksWithAssignmentProgress.Contains(task.Uid);

    internal static HashSet<int> TasksWithAssignmentProgress(ProjectDocument document, CancellationToken token) {
        var result = new HashSet<int>();
        foreach (var assignment in document.Assignments) {
            token.ThrowIfCancellationRequested();
            if (assignment.Task is { } task && (assignment.ActualStart.HasValue || assignment.ActualFinish.HasValue ||
                assignment.PercentWorkComplete > 0 || (assignment.ActualWork?.Minutes ?? 0) != 0 ||
                (assignment.ActualOvertimeWork?.Minutes ?? 0) != 0 || (assignment.ActualCost ?? 0) != 0 ||
                assignment.Stop.HasValue || assignment.Resume.HasValue || HasActualIntervals(assignment.TimephasedData)))
                result.Add(task.Uid);
        }
        return result;
    }

    // Actual work, overtime, cost or task completion recorded only per interval is progress too. A value that can't
    // be read counts, so strict saves ask for the remaining duration instead of guessing.
    private static bool HasActualIntervals(IEnumerable<ProjectTimephasedValue> intervals) {
        foreach (var interval in intervals) {
            if (interval.Type is not (ProjectTimephasedType.AssignmentActualWork or ProjectTimephasedType.AssignmentActualOvertimeWork
                or ProjectTimephasedType.AssignmentActualCost or ProjectTimephasedType.TaskPercentComplete) ||
                string.IsNullOrWhiteSpace(interval.Value)) continue;
            string value = interval.Value!.Trim();
            if (interval.Type is ProjectTimephasedType.AssignmentActualCost or ProjectTimephasedType.TaskPercentComplete) {
                if (IsNonzeroOrUnreadableNumber(value)) return true;
                continue;
            }
            try {
                if (System.Xml.XmlConvert.ToTimeSpan(value) != TimeSpan.Zero) return true;
            } catch (Exception exception) when (exception is FormatException or OverflowException) {
                return true;
            }
        }
        return false;
    }
    // Reads the digits rather than a parsed value, which would round an amount such as 1E-400 to zero.
    private static bool IsNonzeroOrUnreadableNumber(string value) {
        if (!double.TryParse(value, System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out _)) return true;
        foreach (char c in value) {
            if (c is 'e' or 'E') break;
            if (c is >= '1' and <= '9') return true;
        }
        return false;
    }

    internal static int? WrittenTaskDisplayId(ProjectDocument document, ProjectTask task, ref int row) {
        if (!document.StructureChanged && document.Source != null) return task.DisplayId;
        int generated = task.Uid == 0 ? 0 : ++row;
        return task.DisplayId.HasValue ? generated : (int?)null;
    }

    private static XDocument WriteDocument(ProjectDocument document, CancellationToken token) {
        var xml = new XDocument(new XDeclaration("1.0", "utf-8", document.Source?.Xml.Declaration?.Standalone));
        if (document.Source != null && !document.Source.Capturing) {
            foreach (var node in document.Source.Xml.Nodes()) xml.Add(node == document.Source.Xml.Root ? NewNode(document, document, "Project") : node);
        } else xml.Add(new XElement(XName.Get("Project", document.XmlNamespace)));
        var root = xml.Root!;
        if (document.Source == null) root.Add(new XElement(root.Name.Namespace + "SaveVersion", 14));
        ProjectXmlFields.Write(document, root, document, DocumentFields, RootOrder);
        ProjectXmlFields.Write(document.Settings, root, document, ProjectXmlFields.Settings, RootOrder);
        ProjectXmlFields.Apply(document, document.Settings, root, "CalendarUID", ProjectXmlValue.Integer(document.Calendar?.Uid ?? document.Settings.SourceCalendarUid), RootOrder);
        ReplaceContainer(root, "ExtendedAttributes", "ExtendedAttribute", document.CustomFields.Select(field => WriteDefinition(field, document, token)), RootOrder);
        WriteLookupTables(document, root, token);
        ReplaceContainer(root, "Calendars", "Calendar", document.Calendars.Select(calendar => WriteCalendar(calendar, document, token)), RootOrder);
        var links = document.Dependencies.GroupBy(d => d.Successor).ToDictionary(g => g.Key, g => g.ToArray());
        var tasksWithAssignmentProgress = TasksWithAssignmentProgress(document, token);
        int row = 0;
        var levels = new Dictionary<ProjectTask, int>();
        ReplaceContainer(root, "Tasks", "Task", document.AllTasks.Select(task => {
            token.ThrowIfCancellationRequested();
            var node = NewNode(document, task, "Task");
            ProjectXmlFields.Write(task, node, document, ProjectXmlFields.Task, TaskOrder);
            int level = task.Uid == 0 ? 0 : task.Parent != null ? levels[task.Parent] + 1 : 1;
            levels.Add(task, level);
            void Field(string name, string? value) => ProjectXmlFields.Apply(document, task, node, name, value, TaskOrder);
            Field("UID", ProjectXmlValue.Integer(task.Uid));
            Field("ID", ProjectXmlValue.Integer(WrittenTaskDisplayId(document, task, ref row)));
            Field("OutlineLevel", ProjectXmlValue.Integer(document.StructureChanged || document.Source == null ? level : task.SourceOutlineLevel));
            Field("Summary", ProjectXmlValue.Boolean(task.IsSummary));
            Field("CalendarUID", ProjectXmlValue.Integer(task.Calendar?.Uid ?? task.SourceCalendarUid));
            if (!ProjectXmlValue.TryTaskDurationFormat(task, out int? durationFormat))
                throw new InvalidDataException("XML task durations require one shared unit and flags.");
            Field("DurationFormat", ProjectXmlValue.Integer(durationFormat));
            // Project imports a newly authored, unstarted task as zero duration when
            // RemainingDuration is absent. This initial value is a serialization default,
            // not calendar arithmetic or recalculation of an imported schedule.
            if (NeedsRemainingDuration(document, task) && !HasProgress(task, tasksWithAssignmentProgress))
                Field("RemainingDuration", ProjectXmlValue.Duration(task.Duration, document));
            ReplaceChildren(node, "PredecessorLink", links.TryGetValue(task, out var predecessors) ? predecessors.Select(d => WriteDependency(d, document, token)) : Enumerable.Empty<XElement>(), TaskOrder);
            WriteRich(node, task.Baselines, task.CustomFields, task.TimephasedData, document, TaskOrder, token);
            WriteOutlineSelections(task.OutlineCodes, node, TaskOrder, token);
            return node;
        }), RootOrder);
        ReplaceContainer(root, "Resources", "Resource", document.Resources.Select(resource => {
            token.ThrowIfCancellationRequested();
            var node = NewNode(document, resource, "Resource");
            ProjectXmlFields.Write(resource, node, document, ProjectXmlFields.Resource, ResourceOrder);
            ProjectXmlFields.Apply(document, resource, node, "UID", ProjectXmlValue.Integer(resource.Uid), ResourceOrder);
            ProjectXmlFields.Apply(document, resource, node, "CalendarUID", ProjectXmlValue.Integer(resource.Calendar?.Uid ?? resource.SourceCalendarUid), ResourceOrder);
            WriteRich(node, resource.Baselines, resource.CustomFields, resource.TimephasedData, document, ResourceOrder, token);
            WriteResourceCapacity(resource, node, token);
            WriteOutlineSelections(resource.OutlineCodes, node, ResourceOrder, token);
            return node;
        }), RootOrder);
        ReplaceContainer(root, "Assignments", "Assignment", document.Assignments.Select(assignment => {
            token.ThrowIfCancellationRequested();
            var node = NewNode(document, assignment, "Assignment");
            ProjectXmlFields.Write(assignment, node, document, ProjectXmlFields.Assignment, AssignmentOrder);
            ProjectXmlFields.Apply(document, assignment, node, "UID", ProjectXmlValue.Integer(assignment.Uid), AssignmentOrder);
            ProjectXmlFields.Apply(document, assignment, node, "TaskUID", ProjectXmlValue.Integer(assignment.Task?.Uid ?? assignment.SourceTaskUid), AssignmentOrder);
            ProjectXmlFields.Apply(document, assignment, node, "ResourceUID", ProjectXmlValue.Integer(assignment.Resource?.Uid ?? assignment.SourceResourceUid), AssignmentOrder);
            WriteRich(node, assignment.Baselines, assignment.CustomFields, assignment.TimephasedData, document, AssignmentOrder, token);
            return node;
        }), RootOrder);
        return xml;
    }

    private static void WriteRich(XElement node, ProjectCollection<ProjectBaseline> baselines, ProjectCollection<ProjectCustomFieldValue> fields,
        ProjectCollection<ProjectTimephasedValue> timephased, ProjectDocument document, string[] order, CancellationToken token) {
        ReplaceChildren(node, "ExtendedAttribute", fields.Select(field => {
            token.ThrowIfCancellationRequested();
            var result = NewNode(document, field, "ExtendedAttribute");
            ProjectXmlFields.Write(field, result, document, ProjectXmlFields.CustomFieldValue, new[] { "FieldID", "Value", "ValueID", "ValueGUID", "DurationFormat" });
            return result;
        }), order);
        ReplaceChildren(node, "Baseline", baselines.Select(baseline => {
            token.ThrowIfCancellationRequested();
            var result = NewNode(document, baseline, "Baseline");
            ProjectXmlFields.Write(baseline, result, document, ProjectXmlFields.Baseline, BaselineOrder);
            ProjectXmlFields.Apply(document, baseline, result, "DurationFormat", baseline.Duration.HasValue ? ProjectXmlValue.Integer(ProjectXmlValue.DurationFormat(baseline.Duration.Value)) : null, BaselineOrder);
            ReplaceChildren(result, "TimephasedData", baseline.TimephasedData.Select(t => WriteTimephased(t, document, token)), BaselineOrder);
            return result;
        }), order);
        ReplaceChildren(node, "TimephasedData", timephased.Select(t => WriteTimephased(t, document, token)), order);
    }
    private static XElement WriteTimephased(ProjectTimephasedValue value, ProjectDocument document, CancellationToken token) {
        token.ThrowIfCancellationRequested();
        var result = NewNode(document, value, "TimephasedData");
        ProjectXmlFields.Write(value, result, document, ProjectXmlFields.TimephasedValue, new[] { "Type", "UID", "Start", "Finish", "Unit", "Value" });
        return result;
    }
    private static XElement WriteDefinition(ProjectCustomFieldDefinition definition, ProjectDocument document, CancellationToken token) {
        var result = NewNode(document, definition, "ExtendedAttribute");
        var order = "FieldID FieldName CFType Guid ElemType MaxMultiValues UserDef Alias SecondaryPID AutoRollDown DefaultGuid Ltuid SecondaryGuid IsBaseline FieldType RollupType CalculationType Formula RestrictValues ValuelistSortOrder AppendNewValues Default ValueList".Split(' ');
        ProjectXmlFields.Write(definition, result, document, ProjectXmlFields.CustomFieldDefinition, order);
        ReplaceContainer(result, "ValueList", "Value", definition.InlineLookup.Values.Select(value => {
            token.ThrowIfCancellationRequested();
            var node = NewNode(document, value, "Value");
            ProjectXmlFields.Write(value, node, document, ProjectXmlFields.LookupValue, new[] { "ID", "Value", "Description", "GUID" });
            return node;
        }), order);
        return result;
    }

    private static void CaptureSnapshots(ProjectDocument document, CancellationToken token) {
        document.Source!.Capturing = true;
        try { _ = WriteDocument(document, token); }
        finally { document.Source.Capturing = false; }
    }

    private static void InspectPreservedContent(ProjectDocument document, ProjectLoadOptions options, CancellationToken token) {
        var source = document.Source!;
        int count = 0;
        var containers = new HashSet<string>("ExtendedAttributes Calendars Tasks Resources Assignments WeekDays WorkingTimes Exceptions WorkWeeks TimePeriod ValueList AvailabilityPeriods Rates".Split(' '), StringComparer.Ordinal);
        var known = new HashSet<XElement>();
        foreach (var pair in source.Elements) {
            token.ThrowIfCancellationRequested();
            known.Add(pair.Value);
            // Pattern fields are preserved verbatim on imported, unedited exceptions.
            // Only recognize the selectors actually decoded for this specific rule.
            if (pair.Key is ProjectCalendarException { Pattern: { } pattern }) {
                void Recognize(string name) {
                    if (pair.Value.Element(pair.Value.Name.Namespace + name) is XElement scalar) known.Add(scalar);
                }
                Recognize("Type");
                Recognize("Occurrences");
                Recognize("EnteredByOccurrences");
                Recognize(pattern.Type is 2 or 3 ? "Month" : "Period");
                if (pattern.Type == 6) Recognize("DaysOfWeek");
                else if (pattern.Type is 2 or 4) Recognize("MonthDay");
                else {
                    Recognize("MonthItem");
                    Recognize("MonthPosition");
                }
            }
            foreach (string field in source.MappedFields(pair.Key)) {
                token.ThrowIfCancellationRequested();
                foreach (var scalar in pair.Value.Elements(pair.Value.Name.Namespace + field)) known.Add(scalar);
                var period = pair.Value.Element(pair.Value.Name.Namespace + "TimePeriod");
                if (period?.Element(period.Name.Namespace + field) is XElement date) known.Add(date);
            }
        }
        var mirrorFields = new HashSet<string>("DayType DayWorking FromDate ToDate FromTime ToTime WorkingTime".Split(' '), StringComparer.Ordinal);
        foreach (var mirror in source.LegacyCalendarMirrors.Values.Concat(source.RecurrenceMirrors.Values.SelectMany(rows => rows.Select(row => row.Row)))) {
            token.ThrowIfCancellationRequested();
            known.Add(mirror);
            foreach (var node in mirror.Descendants()) {
                token.ThrowIfCancellationRequested();
                if (node.Name.Namespace == mirror.Name.Namespace && mirrorFields.Contains(node.Name.LocalName)) known.Add(node);
            }
        }
        if (source.Xml.Root!.Element(source.Xml.Root.Name.Namespace + "SaveVersion") is XElement version) known.Add(version);
        var pending = new Stack<XElement>(); pending.Push(source.Xml.Root);
        while (pending.Count != 0) {
            token.ThrowIfCancellationRequested();
            var element = pending.Pop();
            bool understood = known.Contains(element) || (element.Name.NamespaceName == source.NamespaceName && containers.Contains(element.Name.LocalName));
            if (!understood || element.Attributes().Any(a => !a.IsNamespaceDeclaration)) {
                source.HasOpaqueStructures = true;
                if (++count <= options.MaxDiagnostics) document.AddReadDiagnostic(ProjectDiagnostics.Create("PROJECT_XML_PRESERVED", OfficeDiagnosticSeverity.Information,
                    "XML content or attributes are retained but not semantically interpreted; structural edits may invalidate their references.", ProjectXmlValue.Location(element.Parent ?? element) + "/" + element.Name.LocalName));
            }
            if (understood) foreach (var child in element.Elements()) pending.Push(child);
        }
        if (count > options.MaxDiagnostics) document.AddReadDiagnostic(ProjectDiagnostics.Create("PROJECT_DIAGNOSTICS_TRUNCATED", OfficeDiagnosticSeverity.Warning,
            "Additional preserved-content diagnostics exceeded MaxDiagnostics.", "/Project"));
    }
}
