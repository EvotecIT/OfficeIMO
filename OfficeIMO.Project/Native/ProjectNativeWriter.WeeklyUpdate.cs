namespace OfficeIMO.Project;

internal sealed partial class ProjectNativeWriter {
    private bool TryWriteQualifiedLagUpdate() {
        const string lagPath = "/Dependency[0]/Lag";
        const string projectFinishPath = "/Settings/FinishDate";
        const string summaryDurationPath = "/Task[UID=0]/Duration";
        const string summaryRemainingPath = "/Task[UID=0]/RemainingDuration";

        var update = _document.QualifiedNativeLagUpdate;
        if (_options.Format != ProjectFileFormat.Mpp14 || _new || update == null ||
            !ReferenceEquals(update.Source, _document.NativeSource) || !update.Source.WeeklyAssignmentProfileQualified || update.Source.Info.IsTemplate ||
            update.Revision != _document.Revision || _document.NativeInfo!.HasSignatureStorage ||
            _document.IsScheduleStale || _document.AreWorkCostTotalsStale ||
            !_changes.SetEquals(update.ExpectedValues.Keys))
            return false;

        foreach (var expected in update.ExpectedValues) {
            _token.ThrowIfCancellationRequested();
            _current.TryGetValue(expected.Key, out var actual);
            if (!Equals(expected.Value, actual)) return false;
        }

        var link = update.Dependency;
        var predecessor = link.Predecessor;
        if (_document.Dependencies.Count != 1 || _document.Dependencies[0] != link || !link.Attached ||
            predecessor == null || link.CrossProject == true || link.CrossProjectName != null ||
            link.Type != ProjectDependencyType.FinishToStart || link.LagPercent.HasValue ||
            link.Lag is not ProjectDuration lag || lag.IsElapsed || lag.IsEstimated ||
            link.Successor.IsMilestone != true || link.Successor.IsManual != false)
            return false;

        if (!_original.TryGetValue(lagPath, out var value) || value is not ProjectDuration storedLag ||
            storedLag.IsElapsed || storedLag.IsEstimated || lag.Unit != storedLag.Unit ||
            storedLag.Value < 0 || lag.Value <= storedLag.Value)
            return false;

        var placeholder = _document.Assignments.SingleOrDefault(ProjectNativeSchedulingProfile.IsWeeklyMilestonePlaceholder);
        if (placeholder == null || placeholder.Task != link.Successor ||
            !_original.TryGetValue(projectFinishPath, out var storedFinishValue) || storedFinishValue is not DateTime storedFinish ||
            _document.Settings.FinishDate is not DateTime finish || finish <= storedFinish)
            return false;

        string milestonePath = Path(link.Successor, "Task");
        string placeholderPath = Path(placeholder, "Assignment");
        string[] datePaths = {
            projectFinishPath, "/Task[UID=0]/Finish", "/Task[UID=0]/EarlyFinish", "/Task[UID=0]/LateFinish",
            milestonePath + "/Start", milestonePath + "/Finish", milestonePath + "/EarlyStart", milestonePath + "/EarlyFinish",
            milestonePath + "/LateStart", milestonePath + "/LateFinish", placeholderPath + "/Start", placeholderPath + "/Finish"
        };
        if (!_changes.SetEquals(datePaths.Concat(new[] { lagPath, summaryDurationPath, summaryRemainingPath })))
            return false;
        foreach (string datePath in datePaths) {
            if (!_original.TryGetValue(datePath, out var before) || !Equals(before, storedFinish) ||
                !_current.TryGetValue(datePath, out var after) || !Equals(after, finish))
                return false;
        }

        int oldNativeDate = unchecked((int)ProjectNativeCreation.Date(storedFinish));
        int newNativeDate = unchecked((int)ProjectNativeCreation.Date(finish));
        using (var tasks = OpenLagScalarTable("Task", 0x14, 0x0b400056)) {
            ReplaceLagDates(tasks, 0, oldNativeDate, newNativeDate, 0x0b400024, 0x0b400026, 0x0b400028);
            ReplaceLagSummaryDuration(tasks, summaryDurationPath, 0x0b40001d);
            ReplaceLagSummaryDuration(tasks, summaryRemainingPath, 0x0b40001f);
            // Project stores two additional copies of an automatic milestone's date.
            ReplaceLagDates(tasks, link.Successor.Uid, oldNativeDate, newNativeDate,
                0x0b400023, 0x0b400024, 0x0b400025, 0x0b400026, 0x0b400027, 0x0b400028, 0x0b400183, 0x0b4004e7);
            tasks.Export(_replacements);
        }

        using (var assignments = OpenLagScalarTable("Assn", 0x17, 0x0f400000)) {
            if (assignments.SourceInteger(placeholder.Uid, 0x0f400001) != link.Successor.Uid ||
                assignments.SourceInteger(placeholder.Uid, 0x0f400002) != placeholder.SourceResourceUid)
                throw new NotSupportedException("The existing native milestone placeholder row could not be verified.");
            // The producer keeps these four caches on the zero-work placeholder row.
            ReplaceLagDates(assignments, placeholder.Uid, oldNativeDate, newNativeDate, 0x0f400014, 0x0f400015, 0x0f400018, 0x0f400108);
            assignments.Export(_replacements);
        }

        using (var dependencies = OpenLagScalarTable("Cons", 0x18, 0x0e400000)) {
            int[] candidates = dependencies.Uids.Where(uid => dependencies.SourceInteger(uid, 0x0e400002) == predecessor.Uid &&
                dependencies.SourceInteger(uid, 0x0e400005) == link.Successor.Uid).ToArray();
            if (candidates.Length != 1 || dependencies.SourceInteger(candidates[0], 0x0e400007) != (int)ProjectDependencyType.FinishToStart ||
                ProjectNativeCodec.NormalizeDurationFormat(dependencies.SourceInteger(candidates[0], 0x0e40000a)) != DurationFormat(storedLag) ||
                dependencies.SourceBoolean(candidates[0], 0x0e40001c) != true)
                throw new NotSupportedException("The existing native finish-to-start relationship row could not be verified.");
            ReplaceLagScalar(dependencies, candidates[0], 0x0e400009, Exact(Minutes(storedLag) * 10), Exact(Minutes(lag) * 10));
            dependencies.Export(_replacements);
        }

        if (!_properties.TryGetValue(0x02400003, out var projectFinish) || projectFinish.Length != 4 ||
            projectFinish.Int32() != oldNativeDate)
            throw new NotSupportedException("The existing native project finish cache could not be verified.");
        _replacements[_profile.Properties] = projectFinish.CopyStreamWithReplacement(BitConverter.GetBytes(newNativeDate));

        foreach (string datePath in datePaths) Handle(datePath);
        Handle(summaryDurationPath);
        Handle(summaryRemainingPath);
        Handle(lagPath);
        return true;
    }

    private ProjectNativeTableEditor OpenLagScalarTable(string name, uint table, uint uid) =>
        new ProjectNativeTableEditor(_file, _properties, name, table, uid, _options.MaxOutputBytes, _token, _profile, scalarUpdatesOnly: true);

    private void ReplaceLagSummaryDuration(ProjectNativeTableEditor tasks, string path, uint field) {
        if (!_original.TryGetValue(path, out var before) || before is not ProjectDuration oldDuration ||
            !_current.TryGetValue(path, out var after) || after is not ProjectDuration duration ||
            (oldDuration.Unit, oldDuration.IsElapsed, oldDuration.IsEstimated) != (duration.Unit, duration.IsElapsed, duration.IsEstimated))
            throw new NotSupportedException("The existing native project summary duration format must be preserved.");

        // Change only the quantity. The producer's estimated-day format can use an alias.
        ReplaceLagScalar(tasks, 0, field, Exact(Minutes(oldDuration) * 10), Exact(Minutes(duration) * 10));
    }

    private static void ReplaceLagDates(ProjectNativeTableEditor editor, int uid, int before, int after, params uint[] fields) {
        foreach (uint field in fields) ReplaceLagScalar(editor, uid, field, before, after);
    }

    private static void ReplaceLagScalar(ProjectNativeTableEditor editor, int uid, uint field, int before, int after) {
        if (editor.SourceInteger(uid, field) != before)
            throw new NotSupportedException("The existing native schedule cache could not be verified: " + field.ToString("X8"));
        editor.Integer(uid, field, after);
    }
}
