namespace OfficeIMO.Project;

internal static partial class ProjectNativeCodec {
    private static void ReadTasks(ProjectDocument document, ProjectNativeTable table, Dictionary<uint, ProjectCustomFieldDefinition> definitions, ProjectLoadOptions options, CancellationToken token) {
        var ordered = new List<ProjectTask>();
        foreach (var record in table.Records) {
            token.ThrowIfCancellationRequested();
            record.Uid = record.Integer(0x0b400056) ?? throw new InvalidDataException("A task has no native UID.");
            if (record.Uid < 0) continue;
            if (record.Uid == 0 && IsSyntheticProjectSummary(document, record)) {
                document.NativeSource!.HasSyntheticSummary = true;
                continue;
            }
            ProjectDuration? delay = null;
            if (document.NativeInfo!.Profile == ProjectNativeProfile.Mpp14) {
                var issue = ProjectNativeSchedulingProfile.CheckTask(record, document, out delay);
                document.NativeSource!.SchedulingProfileIssue ??= issue;
            }
            CheckEntityBudget(document, options);
            if (ordered.Count >= options.MaxTasks)
                throw new OfficeLimitExceededException(OfficeLimitOwners.Project, nameof(ProjectLoadOptions.MaxTasks), options.MaxTasks, message: "Native task budget exceeded.");
            var task = new ProjectTask(document, record.Uid) {
                LevelingDelay = delay,
                IgnoreResourceCalendar = document.NativeInfo.Profile.HasExtendedRecords
                    ? record.Boolean(ProjectNativeSchedulingProfile.IgnoreResourceCalendar) : null,
                DisplayId = record.Integer(0x0b400017), Name = record.Text(0x0b40000e),
                Wbs = record.Text(0x0b400010), Contact = record.Text(0x0b400070), IsNull = false,
                PhysicalPercentComplete = record.Integer(0x0b40045f),
                SourceOutlineLevel = record.Integer(0x0b4000f9), SourceSummary = record.Boolean(0x0b40005c) == true,
                Duration = Duration(record, 0x0b40001d, 0x0b4000b5, document),
                ActualDuration = Duration(record, 0x0b40001c, 0x0b4000b5, document),
                RemainingDuration = Duration(record, 0x0b40001f, 0x0b4000b5, document),
                Start = record.Date(0x0b400023), Finish = record.Date(0x0b400024),
                EarlyStart = record.Date(0x0b400025), EarlyFinish = record.Date(0x0b400026), LateStart = record.Date(0x0b400027), LateFinish = record.Date(0x0b400028),
                FreeSlackMinutes = record.Integer(0x0b400015) / 10m, TotalSlackMinutes = record.Integer(0x0b400016) / 10m,
                Stop = document.NativeInfo!.Profile.Version >= 9 ? record.Date(0x0b400064) : null,
                Resume = document.NativeInfo.Profile.Version >= 9 ? record.Date(0x0b400063) : null,
                ActualStart = record.Date(0x0b400029), ActualFinish = record.Date(0x0b40002a),
                Deadline = record.Date(0x0b4001b5), ConstraintDate = record.Date(0x0b400012),
                ConstraintType = (ProjectConstraintType?)record.Integer(0x0b400011), Type = (ProjectTaskType?)record.Integer(0x0b400080),
                IsManual = document.NativeInfo!.Profile != ProjectNativeProfile.Mpp14 ? false : record.Boolean(0x0b400500),
                IsActive = document.NativeInfo.Profile != ProjectNativeProfile.Mpp14 ? true : record.Boolean(0x0b4004ff), IsMilestone = record.Boolean(0x0b400018),
                FixedCostAccrual = document.NativeInfo.Profile.HasExtendedRecords
                    ? (ProjectCostAccrual?)record.Integer(0x0b4000c8) : null,
                LevelingCanSplit = document.NativeInfo.Profile.HasExtendedRecords ? record.Boolean(0x0b4000fc) : null,
                EarnedValueMethod = document.NativeInfo.Profile.HasExtendedRecords
                    ? (ProjectEarnedValueMethod?)record.Integer(0x0b400462) : null,
                IsCritical = record.Boolean(0x0b400013), EffortDriven = record.Boolean(0x0b400084),
                Work = Work(record, 0x0b400000), ActualWork = Work(record, 0x0b400002), RemainingWork = Work(record, 0x0b400004),
                Cost = record.Number(0x0b400005) / 100m, ActualCost = record.Number(0x0b400007) / 100m,
                RemainingCost = record.Number(0x0b40000a) / 100m, FixedCost = record.Number(0x0b400008) / 100m,
                PercentComplete = record.Integer(0x0b400020), PercentWorkComplete = record.Integer(0x0b400021),
                Priority = table.IsLegacy8 ? ProjectNativeLegacy8Values.Priority(record.Integer(0x0b400019)) : record.Integer(0x0b400019)
            };
            task.Guid = EntityGuid(document, record, 0x0b400477, 1);
            int calendarId = record.Integer(0x0b400191) ?? -1;
            if (document.CalendarIndex.TryGetValue(calendarId, out var calendar)) task.Calendar = calendar;
            else if (calendarId > 0) task.SourceCalendarUid = calendarId;
            ProjectNativeNotes.ReadRecord(document, task, record, token);
            ReadTaskBaseline(document, record, task);
            ReadCustomValues(document, record, definitions, task.CustomFields, true, token);
            if (document.TaskIndex.ContainsKey(task.Uid)) throw new InvalidDataException("Duplicate native task UID.");
            document.TaskIndex.Add(task.Uid, task); ordered.Add(task);
        }
        ordered.Sort((left, right) => (left.DisplayId ?? int.MaxValue).CompareTo(right.DisplayId ?? int.MaxValue));
        var parents = new Stack<ProjectTask>();
        foreach (var task in ordered) {
            int level = task.SourceOutlineLevel ?? throw new InvalidDataException("Native task outline level is absent.");
            if (level < 0) throw new InvalidDataException("Native outline depth exceeds the configured limit.");
            if (level > options.MaxOutlineDepth)
                throw new OfficeLimitExceededException(OfficeLimitOwners.Project, nameof(ProjectLoadOptions.MaxOutlineDepth), options.MaxOutlineDepth, message: "Native outline depth exceeds the configured limit.");
            if ((level == 0) != (task.Uid == 0)) throw new InvalidDataException("Native outline level zero is reserved for task UID zero.");
            while (parents.Count != 0 && parents.Peek().SourceOutlineLevel >= level) parents.Pop();
            // A project summary remains a separate row; ordinary top-level tasks are not its structural children.
            var parent = parents.Count != 0 && parents.Peek().SourceOutlineLevel > 0 ? parents.Peek() : null;
            if (level > 1 && (parent == null || parent.SourceOutlineLevel != level - 1)) throw new InvalidDataException("Native task outline skips a parent level.");
            task.Parent = parent;
            (parent?.Children ?? document.Tasks).Items.Add(task);
            parents.Push(task);
        }
    }

    private static bool IsSyntheticProjectSummary(ProjectDocument document, ProjectNativeRecord record) {
        if (document.NativeSource?.CreatedByOfficeIMO != true || record.Integer(0x0b400017) != 0 || record.Integer(0x0b4000f9) != 0 ||
            record.Boolean(0x0b40005c) != true || record.Text(0x0b40000e) != (document.Name ?? "Project")) return false;
        Guid? projectIdentity = document.Guid ?? document.NativeSource.GeneratedIdentitySeed;
        ProjectNativeValue? identity = record.Value(0x0b400477);
        if (projectIdentity.HasValue && !document.NativeSource.ProjectGuidOmitted && identity?.Length == 16)
            return new Guid(identity.Value.Copy()) == ProjectNativeWriter.DeriveNativeGuid(projectIdentity.Value, 0, ProjectNativeWriter.SyntheticProjectSummaryKind);
        // MPP8/9 schemas have no task GUID field, and an unreadable GUID of the project or the row leaves nothing to compare. Explicit
        // UID-zero tasks written by this package always store their parent's UID; the native-only row does not.
        return (document.NativeInfo!.Profile.Version <= 9 || document.NativeSource.ProjectGuidOmitted || identity.HasValue && identity.Value.Length != 16) &&
            !record.Value(0x0b4000a0).HasValue && !record.Integer(0x0b400019).HasValue && !record.Integer(0x0b400080).HasValue;
    }

    private static readonly uint[] TaskBaselineStarts = { 0x1e2, 0x1ed, 0x1f8, 0x203, 0x20e, 0x220, 0x22b, 0x236, 0x241, 0x24c };

    internal static (uint Work, uint Cost, uint Start, uint Finish, uint Duration, uint Format, uint FixedCost)
        TaskBaselineFields(int number, ProjectNativeProfile profile) {
        bool modern = profile.HasExtendedRecords;
        if (number == 0) return (0x0b400001, 0x0b400006, 0x0b40002b, 0x0b40002c, 0x0b40001b, 0x0b4000b3,
            modern ? 0x0b4001e0u : 0u);
        uint first = 0x0b400000 | TaskBaselineStarts[number - 1];
        return (first + 3, first + 2, first, first + 1, first + 5, first + 6, modern ? first + 7 : 0u);
    }

    private static void ReadTaskBaseline(ProjectDocument document, ProjectNativeRecord record, ProjectTask task) {
        for (int number = 0; number <= TaskBaselineStarts.Length; number++) {
            var ids = TaskBaselineFields(number, document.NativeInfo!.Profile);
            var start = record.Date(ids.Start);
            var finish = record.Date(ids.Finish);
            var work = Work(record, ids.Work);
            var cost = record.Number(ids.Cost) / 100m;
            var duration = Duration(record, ids.Duration, ids.Format, document);
            var fixedCost = ids.FixedCost == 0 ? null : record.Number(ids.FixedCost) / 100m;
            // Slot zero has a fixed-width zero even without a baseline. Numbered slots have
            // optional records whose presence distinguishes an explicit zero from absence.
            if (start == null && finish == null && work == null && cost == null && duration == null &&
                (fixedCost == null || number == 0 && fixedCost == 0m)) continue;
            var item = task.Baselines.Add();
            item.Number = number;
            item.Start = start;
            item.Finish = finish;
            item.Work = work;
            item.Cost = cost;
            item.Duration = duration;
            item.FixedCost = fixedCost;
        }
    }

    private static void ReadDependencies(ProjectDocument document, ProjectNativeTable table, CancellationToken token) {
        foreach (var record in table.Records) {
            token.ThrowIfCancellationRequested();
            record.Uid = record.Integer(0x0e400000) ?? throw new InvalidDataException("Native dependency UID missing.");
            if (record.Uid < 0) continue;
            int predecessorId = record.Integer(0x0e400002) ?? -1, successorId = record.Integer(0x0e400005) ?? -1;
            if (!document.TaskIndex.TryGetValue(successorId, out var successor)) throw new InvalidDataException("Native dependency successor is absent.");
            document.TaskIndex.TryGetValue(predecessorId, out var predecessor);
            var link = new ProjectDependency(document) { Predecessor = predecessor, Successor = successor, SourcePredecessorUid = predecessorId,
                Type = (ProjectDependencyType?)record.Integer(0x0e400007) };
            int format = record.Integer(0x0e40000a) ?? 7;
            if (format == 19 || format == 20 || format == 51 || format == 52) {
                link.LagPercent = record.Integer(0x0e400009); link.LagPercentIsElapsed = format == 20 || format == 52; link.LagPercentIsEstimated = format >= 51;
            }
            else link.Lag = Duration(record, 0x0e400009, 0x0e40000a, document);
            document.Dependencies.Items.Add(link);
            if (predecessor != null) document.DependencyPairs.Add(ProjectDocument.PairKey(predecessorId, successorId));
        }
    }
}
