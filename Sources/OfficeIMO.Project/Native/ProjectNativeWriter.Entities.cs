namespace OfficeIMO.Project;

internal sealed partial class ProjectNativeWriter {
    private void WriteTasks() {
        if (!_new && !ChangedTree("/Task") && !_projectNameChanged && !_projectGuidChanged) return;
        using var editor = Editor("Task", 0x14, 0x0b400056);
        if (_new) {
            for (int i = 0; i < 3; i++) editor.AddReserved(i);
            if (!_document.TaskIndex.ContainsKey(0)) {
                editor.Add(0); editor.Integer(0, 0x0b400056, 0); editor.Integer(0, 0x0b400017, 0); editor.Integer(0, 0x0b4000f9, 0);
                editor.Set(0, 0x0b40000e, Text(_document.Name ?? "Project")); editor.Set(0, 0x0b40005c, new byte[] { 1 });
                Identity(editor, 0, 0x0b400477, SyntheticProjectSummaryGuid());
                SortPosition(editor, 0, 0x0b400479, 1);
            }
        }
        if (!_new && !_document.TaskIndex.ContainsKey(0) && editor.Contains(0)) {
            if (_projectNameChanged) editor.Set(0, 0x0b40000e, Text(_document.Name ?? "Project"));
            if (_projectGuidChanged) Identity(editor, 0, 0x0b400477, SyntheticProjectSummaryGuid());
        }
        if (!_new && !_document.TaskIndex.ContainsKey(0) && ChangedTree("/Task[UID=0]")) {
            AddDiagnostic(ProjectDiagnostics.Create("PROJECT_NATIVE_PROJECT_SUMMARY_REQUIRED", OfficeDiagnosticSeverity.Error,
                "An explicit native project-summary task cannot be deleted. Keep task UID 0 or convert to XML.", "/Task[UID=0]"));
            HandleTree("/Task[UID=0]");
        }
        IEnumerable<int> retained = _document.TaskIndex.Keys;
        if (!_new && _document.NativeSource?.ExternalPredecessorUid is int external)
            retained = retained.Concat(new[] { external });
        Removed(editor, "Task", retained, preserveZero: true);
        int row = 0; var levels = new Dictionary<ProjectTask, int>();
        foreach (var task in _document.AllTasks) {
            _token.ThrowIfCancellationRequested(); string path = Path(task, "Task"); bool added = !editor.Contains(task.Uid);
            if (added) {
                editor.Add(task.Uid); editor.Integer(task.Uid, 0x0b400056, task.Uid);
                Identity(editor, task.Uid, 0x0b400477, EntityGuid(task, 1));
                if (_profile == ProjectNativeProfile.Mpp14) {
                    editor.Set(task.Uid, 0x0b4004ff, new byte[] { 1 }); editor.Set(task.Uid, 0x0b400500, new byte[] { 0 });
                }
            }
            if ((added || Changed(path + "/IsManual")) && !task.IsManual.HasValue)
                Loss("PROJECT_NATIVE_TASK_DEFAULT", "Native output normalizes an absent manual mode to automatic.", path + "/IsManual");
            if ((added || Changed(path + "/IsActive")) && !task.IsActive.HasValue)
                Loss("PROJECT_NATIVE_TASK_DEFAULT", added || _profile != ProjectNativeProfile.Mpp14
                    ? "Native output normalizes an absent active state to active."
                    : "Native output normalizes an absent active state to inactive.", path + "/IsActive");
            if ((added || Changed(path + "/IsNull")) && !task.IsNull.HasValue)
                Loss("PROJECT_NATIVE_TASK_DEFAULT", "Native output normalizes an absent null-task state to false.", path + "/IsNull");
            if (_profile != ProjectNativeProfile.Mpp8) {
                ReportTaskFalseDefault(task.IsMilestone, added, path, "IsMilestone", "milestone");
                ReportTaskFalseDefault(task.IsCritical, added, path, "IsCritical", "critical");
                ReportTaskFalseDefault(task.EffortDriven, added, path, "EffortDriven", "effort-driven");
            }
            int level = task.Uid == 0 ? 0 : task.Parent == null ? 1 : levels[task.Parent] + 1; levels[task] = level;
            if (_profile.HasExtendedRecords) {
                Field(editor, task.Uid, path, "FixedCostAccrual", 0x0b4000c8);
                Field(editor, task.Uid, path, "EarnedValueMethod", 0x0b400462);
                WriteLevelingFlag(editor, task.Uid, path, "LevelingCanSplit", 0x0b4000fc, task.LevelingCanSplit, added);
            }
            WriteTaskFields(editor, task.Uid, path);
            // Without a name field, independent readers treat UID zero as an empty row
            // and discard its dates. Do not patch untouched imported summaries.
            if (task.Uid == 0 && task.Name == null && (added || Changed(path + "/Name")) &&
                (_profile == ProjectNativeProfile.Mpp9 || _profile == ProjectNativeProfile.Mpp14)) {
                editor.Set(0, 0x0b40000e, Text(string.Empty));
                Loss("PROJECT_NATIVE_SUMMARY_NAME_DEFAULT", "An unnamed project summary needs an empty name field to retain its dates. Set Name to an empty string explicitly.", path + "/Name");
            }
            if (_new && _profile.HasExtendedRecords && task.TotalSlackMinutes.HasValue &&
                task.TotalSlackMinutes == ProjectNativeSchedulingProfile.DerivedTotalSlack(task, _token))
                Handle(path + "/TotalSlackMinutes");
            WriteNotes(editor, task, path);
            if (task.IsNull != true) Handle(path + "/IsNull");
            Handle(path + "/Uid"); Handle(path + "/Parent"); Handle(path + "/Position"); Handle(path + "/IsSummary");
            int displayId = task.Uid == 0 ? 0 : ++row;
            CheckDisplayId(task.DisplayId, displayId, path, added);
            if (_new || EntityStructureChanged || added || Changed(path + "/DisplayId")) {
                editor.Integer(task.Uid, 0x0b400017, displayId);
                SortPosition(editor, task.Uid, 0x0b400479, displayId + 1);
                editor.Integer(task.Uid, 0x0b4000f9, level); editor.Integer(task.Uid, 0x0b4000a0, task.Parent?.Uid ?? 0);
                editor.Set(task.Uid, 0x0b40005c, new byte[] { task.IsSummary ? (byte)1 : (byte)0 });
            }
            if (_new || EntityStructureChanged || added || _taskGuidsChanged || _projectGuidChanged) {
                var parent = task.Parent;
                Guid parentGuid = parent != null ? EntityGuid(parent, 1) : task.Uid == 0 ? Guid.Empty
                    : _document.TaskIndex.TryGetValue(0, out var projectSummary) ? EntityGuid(projectSummary, 1) : SyntheticProjectSummaryGuid();
                Identity(editor, task.Uid, 0x0b40047f, parentGuid);
            }
            if (!ProjectXmlValue.TryTaskDurationFormat(task, out _))
                AddDiagnostic(ProjectDiagnostics.Create("PROJECT_NATIVE_DURATION_FORMAT", OfficeDiagnosticSeverity.Error,
                    "Native task duration, actual duration, and remaining duration share one format. Use the same unit and flags.", path));
            WriteBaselines(editor, task.Uid, path, task.Baselines, 0);
            EditBaselineCosts(editor, task, path, task.Baselines, task.TimephasedData);
            if (_new && _profile.HasExtendedRecords && WriteBaselineCurves(editor, task, task.Baselines, task.TimephasedData))
                HandleTree(path + "/Timephased");
            WriteCustomFields(editor, task.Uid, path, task.CustomFields, true);
        }
        editor.Export(_replacements);
    }
    private void WriteResources() {
        if (!_new && !ChangedTree("/Resource") && !_calendarGuidsChanged) return;
        using var editor = Editor("Rsc", 0x15, 0x0c40001b);
        if (_new) {
            for (int i = 0; i < 3; i++) editor.AddReserved(i);
            if (!_document.ResourceIndex.ContainsKey(0)) {
                editor.Add(0); editor.Integer(0, 0x0c40001b, 0); editor.Integer(0, 0x0c400000, 0);
                if (_profile != ProjectNativeProfile.Mpp8) editor.Set(0, 0x0c40012a, new byte[] { 1 });
                if (_profile.HasExtendedRecords) {
                    Identity(editor, 0, 0x0c4002d8, NativeGuid(0, 2));
                    Identity(editor, 0, 0x0c4002d9, Guid.Empty);
                    SortPosition(editor, 0, 0x0c4002da, 1);
                }
            }
        }
        if (!_document.ResourceIndex.ContainsKey(0) && (!_new && ChangedTree("/Resource[UID=0]") ||
            _document.NativeSource?.ReproducedFromDisk == true)) {
            AddDiagnostic(ProjectDiagnostics.Create("PROJECT_NATIVE_RESERVED_RESOURCE_REQUIRED", OfficeDiagnosticSeverity.Error,
                "The reserved native resource cannot be deleted. Keep resource UID 0 or convert to XML.", "/Resource[UID=0]"));
            HandleTree("/Resource[UID=0]");
        }
        Removed(editor, "Resource", _document.ResourceIndex.Keys, preserveZero: true);
        int row = 0;
        foreach (var resource in _document.Resources) {
            _token.ThrowIfCancellationRequested(); string path = Path(resource, "Resource"); bool added = !editor.Contains(resource.Uid);
            int displayId = resource.Uid == 0 ? 0 : ++row;
            CheckDisplayId(resource.DisplayId, displayId, path, added);
            if (added) { editor.Add(resource.Uid); editor.Integer(resource.Uid, 0x0c40001b, resource.Uid);
                Identity(editor, resource.Uid, 0x0c4002d8, EntityGuid(resource, 2)); }
            if (added || EntityStructureChanged || Changed(path + "/DisplayId")) {
                editor.Integer(resource.Uid, 0x0c400000, displayId);
                SortPosition(editor, resource.Uid, 0x0c4002da, displayId + 1);
            }
            if (_profile.HasExtendedRecords) {
                Field(editor, resource.Uid, path, "AccrueAt", 0x0c400013);
                WriteLevelingFlag(editor, resource.Uid, path, "CanLevel", 0x0c4000a3, resource.CanLevel, added);
            }
            WriteResourceFields(editor, resource.Uid, path); Handle(path + "/Uid"); Handle(path + "/Type");
            if ((added || Changed(path + "/IsNull")) && !resource.IsNull.HasValue)
                Loss("PROJECT_NATIVE_RESOURCE_DEFAULT", "Native output normalizes an absent null-resource state to false.", path + "/IsNull");
            if (resource.IsNull != true) Handle(path + "/IsNull");
            if (resource.Calendar != null && resource.Calendar.BaseCalendar == null && resource.Calendar.IsBaseCalendar != false) AddDiagnostic(ProjectDiagnostics.Create("PROJECT_NATIVE_RESOURCE_CALENDAR", OfficeDiagnosticSeverity.Error,
                "Native resources require a resource-specific derived calendar. Create it with Calendars.Add(resourceName, baseCalendar).", path + "/Calendar"));
            if (added || Changed(path + "/Calendar") || _calendarGuidsChanged)
                Identity(editor, resource.Uid, 0x0c4002d9, resource.Calendar == null ? Guid.Empty : EntityGuid(resource.Calendar, 5));
            if (added || Changed(path + "/Type")) {
                if (!resource.Type.HasValue) AddDiagnostic(ProjectDiagnostics.Create("PROJECT_NATIVE_RESOURCE_TYPE", OfficeDiagnosticSeverity.Error,
                    "Native output requires an explicit resource type.", path + "/Type"));
                else {
                    if (_profile != ProjectNativeProfile.Mpp8) editor.Set(resource.Uid, 0x0c40012a,
                        new byte[] { resource.Type == ProjectResourceType.Work ? (byte)1 : (byte)0 });
                    else if (resource.Type != ProjectResourceType.Work) AddDiagnostic(ProjectDiagnostics.Create("PROJECT_NATIVE_RESOURCE_TYPE", OfficeDiagnosticSeverity.Error,
                        "Project 98 output supports work resources only.", path + "/Type"));
                    if (_profile.HasExtendedRecords) editor.Set(resource.Uid, 0x0c4002df,
                        new byte[] { resource.Type == ProjectResourceType.Cost ? (byte)1 : (byte)0 });
                    else if (resource.Type == ProjectResourceType.Cost) AddDiagnostic(ProjectDiagnostics.Create("PROJECT_NATIVE_RESOURCE_TYPE", OfficeDiagnosticSeverity.Error,
                        "Cost resources require MPP12 or later.", path + "/Type"));
                }
            }
            if (_profile.HasExtendedRecords && ChangedTree(path + "/Rate") &&
                editor is ProjectNativeTableEditor modern) WriteRates(modern, resource, path);
            WriteNotes(editor, resource, path);
            WriteBaselines(editor, resource.Uid, path, resource.Baselines, 1);
            EditBaselineCosts(editor, resource, path, resource.Baselines, resource.TimephasedData);
            if (_new && _profile.HasExtendedRecords && WriteBaselineCurves(editor, resource, resource.Baselines, resource.TimephasedData))
                HandleTree(path + "/Timephased");
            WriteCustomFields(editor, resource.Uid, path, resource.CustomFields, false);
        }
        editor.Export(_replacements);
    }
    private bool _reportedLevelingDefault;
    private void WriteLevelingFlag(IProjectNativeTableEditor editor, int uid, string path, string name, uint id, bool? value, bool added) {
        string key = path + "/" + name;
        if (!editor.HasField(id)) return;
        Handle(key);
        if (!added && !Changed(key)) return;
        // A missing model value permits leveling. The native bit has no null state.
        if (added && value == null && !_reportedLevelingDefault) {
            _reportedLevelingDefault = true;
            AddDiagnostic(ProjectDiagnostics.Create("PROJECT_NATIVE_LEVELING_DEFAULT", OfficeDiagnosticSeverity.Information,
                "New tasks and resources without an explicit leveling flag use the enabled native default.", key));
        }
        if (!added && value == null)
            Loss("PROJECT_NATIVE_LEVELING_DEFAULT", "Clearing this flag restores the enabled leveling default.", key);
        editor.Set(uid, id, new byte[] { value != false ? (byte)1 : (byte)0 });
    }

    private void ReportTaskFalseDefault(bool? value, bool added, string path, string field, string description) {
        if ((added || Changed(path + "/" + field)) && !value.HasValue)
            Loss("PROJECT_NATIVE_TASK_DEFAULT", "Native output normalizes an absent " + description + " state to false.", path + "/" + field);
    }
    private void CheckDisplayId(int? requested, int actual, string path, bool added) {
        string key = path + "/DisplayId"; Handle(key);
        if (added && !requested.HasValue)
            Loss("PROJECT_NATIVE_DISPLAY_DEFAULT", "Native output assigns a display ID from collection order to a new row with no requested display ID.", key);
        else if (Changed(key) && requested != actual) AddDiagnostic(ProjectDiagnostics.Create("PROJECT_NATIVE_DISPLAY_ORDER", OfficeDiagnosticSeverity.Error,
            "Native display IDs follow collection order. Move tasks through MoveTo; do not assign a conflicting or absent display ID.", key));
    }
    private void WriteAssignments() {
        if (!_new && !ChangedTree("/Assignment") && !_taskGuidsChanged && !_resourceGuidsChanged) return;
        using var editor = Editor("Assn", 0x17, 0x0f400000);
        Removed(editor, "Assignment", _document.AssignmentIndex.Keys);
        foreach (var assignment in _document.Assignments) {
            _token.ThrowIfCancellationRequested(); string path = Path(assignment, "Assignment");
            bool added = !editor.Contains(assignment.Uid);
            if (added) {
                editor.Add(assignment.Uid); editor.Integer(assignment.Uid, 0x0f400000, assignment.Uid);
                Identity(editor, assignment.Uid, 0x0f40027c, EntityGuid(assignment, 3));
                if (assignment.Task != null) Identity(editor, assignment.Uid, 0x0f40027d, EntityGuid(assignment.Task, 1));
                if (assignment.Resource != null) Identity(editor, assignment.Uid, 0x0f40027e, EntityGuid(assignment.Resource, 2));
                if (_profile.HasExtendedRecords) editor.Set(assignment.Uid, 0x0f400283, new byte[] { 1 });
                if (_profile != ProjectNativeProfile.Mpp8) { editor.Set(assignment.Uid, 0x0f400118, new byte[] { 1 }); editor.Set(assignment.Uid, 0x0f40010d, new byte[] { 1 }); }
                editor.Integer(assignment.Uid, 0x0f400037, 7);
            }
            Handle(path + "/Uid"); WriteAssignmentFields(editor, assignment.Uid, path);
            // A new assignment can omit the scalar. Only write the derived value if
            // the native curve validates the schedule with that same amount.
            ProjectWork? remainingWork = assignment.RemainingWork;
            if (!remainingWork.HasValue && assignment.CanDefaultRemainingWork && assignment.Work is ProjectWork work &&
                (assignment.ActualWork?.Minutes ?? 0m) <= work.Minutes)
                remainingWork = assignment.ActualWork is ProjectWork actual ? ProjectWork.Subtract(work, actual) : work;
            if (_new && assignment.ActualWork?.Minutes == 0 && !assignment.ActualStart.HasValue &&
                assignment.Start.HasValue && assignment.Stop == assignment.Start && assignment.Resume == assignment.Start)
                Loss("PROJECT_NATIVE_STOP_RESUME_DEFAULT", "Project treats stop and resume at the unstarted assignment start as absent.", path + "/Stop");
            bool invalidDelay = false;
            bool curvesReady = _new && (_profile.HasExtendedRecords
                ? WriteBaselineCurves(editor, assignment, assignment.Baselines, assignment.TimephasedData)
                : assignment.TimephasedData.All(t => t.Type is ProjectTimephasedType.AssignmentRemainingWork or ProjectTimephasedType.AssignmentActualWork));
            if (curvesReady && _profile.HasExtendedRecords) {
                for (int i = 0; i < assignment.TimephasedData.Count; i++)
                    if (assignment.TimephasedData[i].Type is not (ProjectTimephasedType.AssignmentRemainingWork or ProjectTimephasedType.AssignmentActualWork)) {
                        string row = path + "/Timephased[" + i + "]/";
                        Handle(row + "Type"); Handle(row + "Uid"); Handle(row + "Unit");
                        Handle(row + "Start"); Handle(row + "Finish"); Handle(row + "Value");
                    }
            }
            if (_new && (_profile.HasExtendedRecords || _profile == ProjectNativeProfile.Mpp9 &&
                assignment.TimephasedData.Count == 0 && assignment.Units?.Value == 1m) &&
                editor.HasField(ProjectNativeSchedulingProfile.RemainingWorkCurve) &&
                curvesReady && assignment.TimephasedData.All(t => t.Type != ProjectTimephasedType.AssignmentActualWork) &&
                ProjectNativeSchedulingProfile.TryEncodeRemainingWork(assignment, remainingWork, _profile, _token, out var curve, out invalidDelay)) {
                editor.Set(assignment.Uid, ProjectNativeSchedulingProfile.RemainingWorkCurve, curve);
                WriteDefaultRemainingWork();
                if (!remainingWork.HasValue)
                    Loss("PROJECT_NATIVE_REMAINING_WORK", "Project reads absent remaining work as zero. For unstarted flat assignments set RemainingWork to Work or calculate assignments before saving.", path + "/RemainingWork");
                if (assignment.WorkContour == ProjectWorkContour.Custom)
                    editor.Set(assignment.Uid, ProjectNativeSchedulingProfile.AssignmentContourFlag, new byte[] { 1 });
                HandleTree(path + "/Timephased");
                Handle(path + "/WorkContour");
                if (assignment.PercentWorkComplete == 0) Handle(path + "/PercentWorkComplete");
            } else if (_new && _profile.Version >= 9 &&
                editor.HasField(ProjectNativeSchedulingProfile.RemainingWorkCurve) &&
                editor.HasField(ProjectNativeSchedulingProfile.HasActualWorkCurve) &&
                editor.HasField(ProjectNativeSchedulingProfile.ActualWorkCurve) &&
                curvesReady && ProjectNativeSchedulingProfile.TryEncodeProgress(assignment, remainingWork, _profile, _token, out var completed, out var pending)) {
                editor.Set(assignment.Uid, ProjectNativeSchedulingProfile.HasActualWorkCurve, new byte[] { 1 });
                editor.Set(assignment.Uid, ProjectNativeSchedulingProfile.ActualWorkCurve, completed);
                editor.Set(assignment.Uid, ProjectNativeSchedulingProfile.RemainingWorkCurve, pending);
                WriteDefaultRemainingWork();
                HandleTree(path + "/Timephased");
                Handle(path + "/WorkContour");
                Handle(path + "/PercentWorkComplete");
                Handle(path + "/ActualStart");
                Handle(path + "/ActualFinish");
            } else if (added && (assignment.Resource?.Type ?? ProjectResourceType.Work) == ProjectResourceType.Work &&
                (assignment.Work?.Minutes > 0 || assignment.ActualWork?.Minutes > 0 || assignment.RemainingWork?.Minutes > 0)) {
                // Project can reset the task duration and work on open even when the scalar fields survive a binary read.
                Loss("PROJECT_NATIVE_WORK_CURVE", "Project can discard assignment work and change task dates without dated work records. Supply supported progress data or calculate unstarted assignments before saving.", path + "/Work");
            }
            // A later save must not keep the amount derived from the earlier totals, so it is replaced or cleared.
            // Generation 8 never stores a derived amount.
            if (!_new && _profile != ProjectNativeProfile.Mpp8 && assignment.CanDefaultRemainingWork && !assignment.RemainingWork.HasValue &&
                (added || Changed(path + "/Work") || Changed(path + "/ActualWork") || Changed(path + "/RemainingWork")))
                Field(editor, assignment.Uid, path, "RemainingWork", AssignmentRemainingWork, Kind.Work, force: true, defaultValue: remainingWork);
            if (invalidDelay)
                Loss("PROJECT_NATIVE_ASSIGNMENT_DELAY", "The assignment start does not match the task start and working delay. Recalculate with CalculateAssignments enabled before saving.", path + "/DelayMinutes");
            if ((_taskGuidsChanged || Changed(path + "/Task")) && assignment.Task != null) Identity(editor, assignment.Uid, 0x0f40027d, EntityGuid(assignment.Task, 1));
            if ((_resourceGuidsChanged || Changed(path + "/Resource")) && assignment.Resource != null) Identity(editor, assignment.Uid, 0x0f40027e, EntityGuid(assignment.Resource, 2));
            WriteNotes(editor, assignment, path);
            WriteBaselines(editor, assignment.Uid, path, assignment.Baselines, 2);
            EditBaselineCosts(editor, assignment, path, assignment.Baselines, assignment.TimephasedData);

            void WriteDefaultRemainingWork() {
                if (!assignment.RemainingWork.HasValue && remainingWork is ProjectWork inferred)
                    Field(editor, assignment.Uid, path, "RemainingWork", AssignmentRemainingWork, Kind.Work,
                        force: true, defaultValue: inferred);
            }
        }
        editor.Export(_replacements);
    }
    private void WriteDependencies() {
        // Dependency IDs are container-local. Keep all untouched dependency records verbatim.
        if (!_new && !ChangedTree("/Dependency") && !_taskGuidsChanged) return;
        Handle("/Dependency/Count");
        using var editor = Editor("Cons", 0x18, 0x0e400000);
        var sourceLinks = editor.Uids.ToDictionary(uid =>
            (Predecessor: editor.SourceInteger(uid, 0x0e400002) ?? -1, Successor: editor.SourceInteger(uid, 0x0e400005) ?? -1), uid => uid);
        var desiredLinks = new HashSet<(int Predecessor, int Successor)>(_document.Dependencies.Select(link =>
            (link.Predecessor?.Uid ?? link.SourcePredecessorUid, link.Successor.Uid)));
        foreach (var pair in sourceLinks.Where(pair => !desiredLinks.Contains(pair.Key))) editor.Delete(pair.Value);
        int nextUid = 1;
        int index = 0;
        foreach (var link in _document.Dependencies) {
            _token.ThrowIfCancellationRequested(); string path = "/Dependency[" + index++ + "]";
            foreach (string name in new[] { "Predecessor", "Successor", "Type", "CrossProject", "CrossProjectName", "Lag", "LagPercent", "LagPercentIsElapsed", "LagPercentIsEstimated" }) Handle(path + "/" + name);
            if (link.CrossProject == true || link.CrossProjectName != null) {
                AddDiagnostic(ProjectDiagnostics.Create("PROJECT_NATIVE_CROSS_PROJECT_DEPENDENCY", OfficeDiagnosticSeverity.Error,
                    "Native output cannot represent cross-project dependencies. Remove the link or save as Project XML.", path));
                continue;
            }
            if (!link.Type.HasValue) Loss("PROJECT_NATIVE_DEPENDENCY_DEFAULT",
                "Native output normalizes an absent dependency type to Finish-to-Start.", path + "/Type");
            if (!link.Lag.HasValue && !link.LagPercent.HasValue) Loss("PROJECT_NATIVE_DEPENDENCY_DEFAULT",
                "Native output normalizes an absent dependency lag to zero working days.", path + "/Lag");
            if (!sourceLinks.TryGetValue((link.Predecessor?.Uid ?? link.SourcePredecessorUid, link.Successor.Uid), out int uid)) {
                while (editor.Contains(nextUid)) nextUid = checked(nextUid + 1);
                uid = nextUid; editor.Add(uid);
            }
            editor.Integer(uid, 0x0e400000, uid);
            Identity(editor, uid, 0x0e400015, NativeGuid(uid, 4));
            editor.Integer(uid, 0x0e400002, link.Predecessor?.Uid ?? link.SourcePredecessorUid); editor.Integer(uid, 0x0e400005, link.Successor.Uid);
            editor.Integer(uid, 0x0e400007, (int)(link.Type ?? ProjectDependencyType.FinishToStart));
            editor.Integer(uid, 0x0e400009, link.LagPercent.HasValue ? Exact(link.LagPercent.Value) : link.Lag.HasValue ? Exact(Minutes(link.Lag.Value) * 10) : 0);
            editor.Integer(uid, 0x0e40000a, link.LagPercent.HasValue ? link.PercentageLagFormat : link.Lag.HasValue ? DurationFormat(link.Lag.Value) : 7);
            if (link.Predecessor != null) Identity(editor, uid, 0x0e400016, EntityGuid(link.Predecessor, 1));
            Identity(editor, uid, 0x0e400017, EntityGuid(link.Successor, 1));
            if (_profile == ProjectNativeProfile.Mpp14) editor.Set(uid, 0x0e40001c, new byte[] { 1 });
        }
        foreach (var old in Original("/Dependency").Where(p => !_current.ContainsKey(p.Key))) Handle(old.Key);
        editor.Export(_replacements);
    }
}
