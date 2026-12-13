using System.Xml.Linq;

namespace OfficeIMO.Project.Tests;

public sealed class ProjectSchedulingTests {
    private static readonly DateTime Monday = new DateTime(2026, 10, 5, 8, 0, 0);
    private static ProjectDocument Standard() {
        var document = ProjectDocument.Create(); document.Settings.StartDate = Monday; document.Settings.ScheduleFromStart = true;
        var calendar = document.Calendars.Add("Standard"); document.Calendar = calendar;
        foreach (DayOfWeek day in Enum.GetValues(typeof(DayOfWeek)))
            calendar.SetWorkingDay(day, day == DayOfWeek.Saturday || day == DayOfWeek.Sunday ? Array.Empty<ProjectWorkingTime>() :
                new[] { ProjectWorkingTime.Hours(8, 12), ProjectWorkingTime.Hours(13, 17) });
        return document;
    }
    [Theory]
    [InlineData("Branches", true)]
    [InlineData("PathDeadline", true)]
    [InlineData("Future", true)]
    [InlineData("Reverse", true)]
    [InlineData("BackDefault", true)]
    [InlineData("BackSingle", false)]
    [InlineData("MixedBack", false)]
    [InlineData("BackFalse", false)]
    public void PathBoundariesAndSchedulingPreferencesMatchProject(string fixture, bool multiple) {
        string FileName(string extension) => ProjectNativeTests.Fixture(fixture + extension, "Project2024Interactions");
        using var xml = ProjectDocument.Load(FileName(".xml"));
        using var native = ProjectDocument.Load(FileName(".mpp"));
        foreach (var source in new[] { xml, native }) {
            Assert.Equal(multiple, source.Settings.MultipleCriticalPaths);
            var result = source.CalculateSchedule(new ProjectScheduleOptions { RejectUnsupportedNativeTiming = true });
            result.Report.ThrowIfErrors();
            var leaves = result.Tasks.Where(t => t.TaskUid > 0).ToArray();
            Assert.Equal(6, leaves.Length);
            foreach (var row in leaves) {
                var expected = xml.Tasks.GetByUid(row.TaskUid);
                Assert.Equal(expected.Start, row.Start);
                Assert.Equal(expected.Finish, row.Finish);
                Assert.Equal(expected.EarlyStart, row.EarlyStart);
                Assert.Equal(expected.EarlyFinish, row.EarlyFinish);
                Assert.Equal(expected.LateStart, row.LateStart);
                Assert.Equal(expected.LateFinish, row.LateFinish);
                Assert.Equal(expected.FreeSlackMinutes, row.FreeSlackMinutes);
                Assert.Equal(expected.TotalSlackMinutes, row.TotalSlackMinutes);
                Assert.Equal(expected.IsCritical, row.IsCritical);
            }
            Assert.False(source.IsModified);
        }
    }

    [Fact]
    public void MultiplePathsSurviveStrictNativeAndXmlSaveAndInvalidateOlderResults() {
        using var project = Standard();
        var shortTask = project.Tasks.Add("Short");
        shortTask.Duration = ProjectDuration.WorkingDays(1);
        project.Tasks.Add("Long").Duration = ProjectDuration.WorkingDays(3);
        var original = project.CalculateSchedule();
        Assert.Equal(960m, original.Tasks.Single(t => t.TaskUid == shortTask.Uid).TotalSlackMinutes);
        project.Settings.MultipleCriticalPaths = true;
        Assert.Throws<InvalidOperationException>(() => project.ApplySchedule(original));
        project.Recalculate(new ProjectScheduleOptions { CalculateAssignments = true });
        using var xml = ProjectDocument.Parse(project.ToXml());
        Assert.True(xml.Settings.MultipleCriticalPaths);
        using var output = new MemoryStream();
        project.Save(output, new ProjectSaveOptions { Format = ProjectFileFormat.Mpp14 });
        output.Position = 0;
        using var reopened = ProjectDocument.Load(output);
        Assert.True(reopened.Settings.MultipleCriticalPaths);
        Assert.True(reopened.Tasks.GetByUid(shortTask.Uid).IsCritical);
        Assert.Equal(0m, reopened.Tasks.GetByUid(shortTask.Uid).TotalSlackMinutes);
        Assert.Contains(project.AssessSave(new ProjectSaveOptions { Format = ProjectFileFormat.Mpx4 }).Diagnostics,
            d => d.Location == "/Settings/MultipleCriticalPaths" && d.LossKind != OfficeConversionLossKind.None);
    }

    [Theory]
    [InlineData(1)]
    [InlineData(2)]
    public void NativeCriticalLimitIncludesPositiveSlackAndAllowsAnExplicitZero(int days) {
        var file = ProjectNativeTests.Fixture("Limit" + days + ".mpp", "Project2024Interactions");
        using var native = ProjectDocument.Load(file);
        Assert.Equal(days, native.Settings.CriticalSlackLimitDays);
        var options = new ProjectScheduleOptions { RejectUnsupportedNativeTiming = true };
        var calculated = native.CalculateSchedule(options);
        calculated.Report.ThrowIfErrors();
        var tasks = calculated.Tasks.Where(t => t.TaskUid > 0).OrderBy(t => t.TaskUid).ToArray();
        Assert.Equal(new[] { 960m, 480m, 0m }, tasks.Select(t => t.TotalSlackMinutes));
        Assert.Equal(new[] { days == 2, true, true }, tasks.Select(t => t.IsCritical));
        options.CriticalSlackMinutes = 0;
        var overridden = native.CalculateSchedule(options);
        overridden.Report.ThrowIfErrors();
        Assert.Equal(new[] { false, false, true }, overridden.Tasks.Where(t => t.TaskUid > 0).OrderBy(t => t.TaskUid).Select(t => t.IsCritical));
        Assert.False(native.IsModified);
        Assert.Equal(days, native.Settings.CriticalSlackLimitDays);
    }

    [Fact]
    public void StrictCriticalLimitChangeRetainsTheThresholdAndDerivedSlack() {
        using var project = ProjectDocument.Create();
        project.Settings.StartDate = new DateTime(2026, 10, 5, 8, 0, 0);
        project.Calendar = project.Calendars.AddStandardWorkingWeek();
        for (int days = 1; days <= 3; days++)
            project.Tasks.Add("Parallel " + days).Duration = ProjectDuration.WorkingDays(days);
        var schedule = new ProjectScheduleOptions { CalculateAssignments = true };
        project.Settings.CriticalSlackLimitDays = 1;
        project.Recalculate(schedule);
        using var output = new MemoryStream();
        project.Save(output, new ProjectSaveOptions { Format = ProjectFileFormat.Mpp14 });
        output.Position = 0;
        using var copy = ProjectDocument.Load(output);
        Assert.Equal(1, copy.Settings.CriticalSlackLimitDays);
        Assert.False(copy.Tasks.GetByUid(1).IsCritical);
        Assert.True(copy.Tasks.GetByUid(2).IsCritical);
        Assert.Equal(480m, copy.Tasks.GetByUid(2).TotalSlackMinutes);
        copy.Settings.CriticalSlackLimitDays = 2;
        copy.Recalculate(schedule);
        using var updated = copy.Clone();
        Assert.Equal(2, updated.Settings.CriticalSlackLimitDays);
        Assert.True(updated.Tasks.GetByUid(1).IsCritical);
        Assert.Equal(960m, updated.Tasks.GetByUid(1).TotalSlackMinutes);
    }

    [Theory]
    [InlineData("deadline", false)]
    [InlineData("constraint", true)]
    [InlineData("constraint", false)]
    [InlineData("late", false)]
    public void SummarySchedulingBoundsAreRejected(string bound, bool backward) {
        using var document = Standard();
        document.Settings.ScheduleFromStart = !backward;
        if (backward) { document.Settings.StartDate = null; document.Settings.FinishDate = Monday.AddDays(5); }
        var summary = document.Tasks.AddSummary("Bounded summary");
        summary.Children.Add("Work").Duration = ProjectDuration.WorkingDays(1);
        if (bound == "deadline") summary.Deadline = Monday;
        else if (bound == "late") summary.ConstraintType = ProjectConstraintType.AsLateAsPossible;
        else { summary.ConstraintType = ProjectConstraintType.MustStartOn; summary.ConstraintDate = Monday.AddDays(1); }
        var result = document.CalculateSchedule();
        Assert.Contains(result.Report.Diagnostics, diagnostic => diagnostic.Code == "PROJECT_SUMMARY_BOUND_PROFILE"
            && diagnostic.Severity == OfficeDiagnosticSeverity.Error && diagnostic.Location == "/Task[UID=" + summary.Uid + "]");
        Assert.Throws<InvalidDataException>(() => document.ApplySchedule(result));
    }
    [Fact]
    public void CalendarArithmeticTraversesSplitShiftsExceptionsAndInheritedWorkWeeks() {
        using var document = Standard();
        var parent = document.Calendar!;
        var closure = parent.Exceptions.Add(); closure.FromDate = Monday.AddDays(1).Date; closure.ToDate = closure.FromDate; closure.IsWorking = false;
        var child = document.Calendars.Add("Derived", parent);
        var summer = child.WorkWeeks.Add(); summer.FromDate = Monday.Date; summer.ToDate = Monday.AddDays(4).Date;
        summer.SetWorkingDay(DayOfWeek.Wednesday, ProjectWorkingTime.Hours(9, 12));
        Assert.Equal(Monday.AddDays(2).AddHours(4), child.AddWorkingMinutes(Monday, 660));
        Assert.Equal(660, child.WorkingMinutesBetween(Monday, Monday.AddDays(2).AddHours(4)));
        Assert.Equal(Monday, child.AddWorkingMinutes(Monday.AddDays(2).AddHours(4), -660));
        string xml = document.ToXml();
        using var reload = ProjectDocument.Parse(xml);
        Assert.Single(reload.Calendars.GetByUid(child.Uid).WorkWeeks);
        Assert.Equal(660, reload.Calendars.GetByUid(child.Uid).WorkingMinutesBetween(Monday, Monday.AddDays(2).AddHours(4)));
    }
    [Fact]
    public void ReloadedWorkWeeksPermitIntervalAndStructuralEditsWithoutLossPermission() {
        using var document = Standard();
        var week = document.Calendar!.WorkWeeks.Add(); week.FromDate = Monday.Date; week.ToDate = Monday.AddDays(4).Date;
        week.SetWorkingDay(DayOfWeek.Wednesday, ProjectWorkingTime.Hours(9, 12));
        using var reload = ProjectDocument.Parse(document.ToXml());
        reload.Calendar!.WorkWeeks[0].SetWorkingDay(DayOfWeek.Wednesday, ProjectWorkingTime.Hours(10, 12));
        reload.Tasks.Add("Added after reload");
        using var edited = ProjectDocument.Parse(reload.ToXml());
        Assert.Equal("Added after reload", edited.Tasks.Single().Name);
        Assert.Single(edited.Calendar!.WorkWeeks);
        Assert.Equal(120, edited.Calendar.WorkingMinutesBetween(Monday.AddDays(2), Monday.AddDays(2).AddHours(4)));
    }
    [Fact]
    public void OvernightShiftsAndLocalDstBoundaryDoNotDependOnMachineTimezone() {
        using var document = Standard(); var calendar = document.Calendar!;
        foreach (DayOfWeek day in Enum.GetValues(typeof(DayOfWeek))) calendar.SetWorkingDay(day);
        calendar.SetWorkingDay(DayOfWeek.Saturday, ProjectWorkingTime.Hours(22, 6));
        var start = new DateTime(2026, 10, 24, 22, 0, 0);
        Assert.Equal(start.AddHours(8), calendar.AddWorkingMinutes(start, 480));
        Assert.Equal(480, calendar.WorkingMinutesBetween(start, start.AddHours(8)));
        Assert.Equal(360, calendar.WorkingMinutesBetween(start.AddHours(2), start.AddHours(8)));
        Assert.Throws<ArgumentException>(() => calendar.AddWorkingMinutes(DateTime.SpecifyKind(start, DateTimeKind.Utc), 1));
    }
    [Fact]
    public void ClosedCalendarSearchIsBoundedAndCancelable() {
        using var document = Standard();
        foreach (DayOfWeek day in Enum.GetValues(typeof(DayOfWeek))) document.Calendar!.SetWorkingDay(day);
        Assert.Throws<InvalidOperationException>(() => document.Calendar!.AddWorkingMinutes(Monday, 1, 10));
        Assert.Throws<OperationCanceledException>(() => document.Calendar!.AddWorkingMinutes(Monday, 1, cancellationToken: new CancellationToken(true)));
    }
    [Fact]
    public void CriticalPathRollupsAndExplicitApplyKeepStoredDatesSeparate() {
        using var document = Standard();
        var summary = document.Tasks.AddSummary("Delivery");
        var a = summary.Children.Add("A"); a.Duration = ProjectDuration.WorkingDays(2);
        var b = summary.Children.Add("B"); b.Duration = ProjectDuration.WorkingDays(1);
        var c = summary.Children.Add("C"); c.Duration = ProjectDuration.WorkingDays(1);
        document.Dependencies.Add(a, c); document.Dependencies.Add(b, c);
        var before = document.Revision; var schedule = document.CalculateSchedule(); schedule.Report.ThrowIfErrors();
        Assert.Equal(before, document.Revision); Assert.Null(a.Start);
        var shortTask = schedule.Tasks.Single(t => t.TaskUid == b.Uid);
        Assert.Equal(480, shortTask.TotalSlackMinutes); Assert.Equal(480, shortTask.FreeSlackMinutes); Assert.False(shortTask.IsCritical);
        var finish = schedule.Tasks.Single(t => t.TaskUid == summary.Uid).Finish;
        Assert.Equal(Monday.AddDays(2).AddHours(9), finish);
        document.ApplySchedule(schedule); Assert.Equal(Monday, a.Start); Assert.False(document.IsScheduleStale);
        Assert.True(document.AreWorkCostTotalsStale);
        Assert.Contains(document.Validate().Diagnostics, d => d.Code == "PROJECT_WORK_COST_STALE");
        Assert.Throws<InvalidOperationException>(() => document.ApplySchedule(schedule));
        var fresh = document.CalculateSchedule(); a.Name = "Renamed";
        Assert.Throws<InvalidOperationException>(() => document.ApplySchedule(fresh));
    }
    [Fact]
    public void ImportedCriticalSlackUsesProjectDayLengthUnlessOptionIsExplicit() {
        using var authored = Standard();
        authored.Settings.MinutesPerDay = 420;
        authored.Tasks.Add("Driving task").Duration = ProjectDuration.WorkingMinutes(900);
        var atLimit = authored.Tasks.Add("At critical slack limit");
        atLimit.Duration = ProjectDuration.WorkingMinutes(480);
        var aboveLimit = authored.Tasks.Add("Above critical slack limit");
        aboveLimit.Duration = ProjectDuration.WorkingMinutes(479);
        foreach (var task in authored.Tasks) task.RemainingDuration = task.Duration;
        var xml = XDocument.Parse(authored.ToXml());
        var root = xml.Root!;
        root.Element(root.Name.Namespace + "MinutesPerDay")!
            .AddBeforeSelf(new XElement(root.Name.Namespace + "CriticalSlackLimit", 1));
        using var document = ProjectDocument.Parse(xml.ToString());
        Assert.Equal(1, document.Settings.CriticalSlackLimitDays);

        var calculated = document.CalculateSchedule(new ProjectScheduleOptions { MaxCalendarDays = 30 });
        calculated.Report.ThrowIfErrors();
        var boundary = calculated.Tasks.Single(task => task.TaskUid == atLimit.Uid);
        var above = calculated.Tasks.Single(task => task.TaskUid == aboveLimit.Uid);
        Assert.Equal(420m, boundary.TotalSlackMinutes);
        Assert.True(boundary.IsCritical);
        Assert.Equal(421m, above.TotalSlackMinutes);
        Assert.False(above.IsCritical);

        var explicitZero = document.CalculateSchedule(new ProjectScheduleOptions { CriticalSlackMinutes = 0 });
        explicitZero.Report.ThrowIfErrors();
        Assert.False(explicitZero.Tasks.Single(task => task.TaskUid == atLimit.Uid).IsCritical);

        document.Settings.CriticalSlackLimitDays = 2;
        using var reopened = ProjectDocument.Parse(document.ToXml());
        Assert.Equal(2, reopened.Settings.CriticalSlackLimitDays);
        Assert.Throws<InvalidOperationException>(() => document.ApplySchedule(calculated));
    }

    [Theory]
    [InlineData(ProjectFileFormat.Mpp12, "PROJECT_NATIVE_FIELD_LOSS")]
    [InlineData(ProjectFileFormat.Mpx4, "PROJECT_MPX_FIELD_LOSS")]
    public void ConversionReportsCriticalSlackLimitAsUnrepresented(ProjectFileFormat format, string lossCode) {
        using var document = Standard();
        document.Settings.CriticalSlackLimitDays = 1;

        var report = document.AssessSave(new ProjectSaveOptions { Format = format });
        report.ThrowIfErrors();
        Assert.Contains(report.Diagnostics, diagnostic => diagnostic.Code == lossCode &&
            diagnostic.Location == "/Settings/CriticalSlackLimitDays" && diagnostic.LossKind != OfficeConversionLossKind.None);
    }

    [Theory]
    [InlineData(ProjectFileFormat.Mpp14)]
    [InlineData(ProjectFileFormat.Mpx4)]
    public void ConversionAcceptsTheExplicitDefaultCriticalSlackLimit(ProjectFileFormat format) {
        using var authored = Standard();
        var xml = XDocument.Parse(authored.ToXml());
        var root = xml.Root!;
        var ns = root.Name.Namespace;
        root.Element(ns + "CurrencyCode")!.Remove();
        root.Element(ns + "DaysPerMonth")!.Remove();
        using var mspdi = ProjectDocument.Parse(xml.ToString());
        mspdi.Settings.CriticalSlackLimitDays = 0;
        using var imported = ProjectDocument.Parse(mspdi.ToXml());
        Assert.Equal(0, imported.Settings.CriticalSlackLimitDays);

        var options = new ProjectSaveOptions { Format = format };
        imported.AssessSave(options).ThrowIfLoss();
        using var destination = new MemoryStream();
        imported.Save(destination, options);

        using var reopened = ProjectDocument.Load(destination);
        Assert.Equal(0, reopened.Settings.CriticalSlackLimitDays ?? 0);
        Assert.Equal("Standard", reopened.Calendar?.Name);
    }

    [Theory]
    [InlineData(ProjectDependencyType.FinishToStart, 2, 10)]
    [InlineData(ProjectDependencyType.StartToStart, 0, 10)]
    [InlineData(ProjectDependencyType.FinishToFinish, 1, 10)]
    [InlineData(ProjectDependencyType.StartToFinish, -3, 10)]
    public void DependencyKindsUseBothEndpoints(ProjectDependencyType type, int days, int hour) {
        using var document = Standard();
        var a = document.Tasks.Add("Predecessor"); a.Duration = ProjectDuration.WorkingDays(2);
        var b = document.Tasks.Add("Successor"); b.Duration = ProjectDuration.WorkingDays(1);
        document.Dependencies.Add(a, b, type).Lag = ProjectDuration.WorkingHours(2);
        var result = document.CalculateSchedule(); result.Report.ThrowIfErrors();
        Assert.Equal(Monday.Date.AddDays(days).AddHours(hour), result.Tasks.Single(t => t.TaskUid == b.Uid).Start);
    }
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void PositivePercentageAndNegativeDurationLagAreDeterministic(bool percentage) {
        using var document = Standard();
        var a = document.Tasks.Add("Predecessor"); a.Duration = ProjectDuration.WorkingDays(2);
        var b = document.Tasks.Add("Successor"); b.Duration = ProjectDuration.WorkingDays(1);
        var link = document.Dependencies.Add(a, b);
        if (percentage) link.LagPercent = 50; else link.Lag = ProjectDuration.WorkingDays(-1);
        var result = document.CalculateSchedule(); result.Report.ThrowIfErrors();
        Assert.Equal(Monday.AddDays(percentage ? 3 : 1), result.Tasks.Single(t => t.TaskUid == b.Uid).Start);
    }
    [Fact]
    public void BackwardSchedulingAndDeadlinesExposeFloatWithoutMutatingTheDocument() {
        using var document = Standard(); document.Settings.ScheduleFromStart = false; document.Settings.FinishDate = Monday.AddDays(4).AddHours(9);
        var a = document.Tasks.Add("A"); a.Duration = ProjectDuration.WorkingDays(2);
        var b = document.Tasks.Add("B"); b.Duration = ProjectDuration.WorkingDays(1); document.Dependencies.Add(a, b);
        var result = document.CalculateSchedule(); result.Report.ThrowIfErrors();
        Assert.Equal(Monday.AddDays(2), result.Tasks.Single(t => t.TaskUid == a.Uid).Start);
        Assert.Equal(document.Settings.FinishDate, result.Tasks.Single(t => t.TaskUid == b.Uid).Finish);
        document.Settings.ScheduleFromStart = true; b.Deadline = Monday.AddDays(1).AddHours(9);
        result = document.CalculateSchedule(); result.Report.ThrowIfErrors();
        Assert.Equal(-480, result.Tasks.Single(t => t.TaskUid == b.Uid).TotalSlackMinutes);
        Assert.Contains(result.Report.Diagnostics, d => d.Code == "PROJECT_DEADLINE_MISSED");
    }
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void BackwardStartNoLaterThanSnapsTheWholeTaskBeforeNonworkingTime(bool assignments) {
        using var document = Standard(); document.Settings.ScheduleFromStart = false;
        document.Settings.FinishDate = Monday.AddDays(14).AddHours(9);
        var task = document.Tasks.Add("Constrained"); task.Duration = ProjectDuration.WorkingDays(1);
        task.ConstraintType = ProjectConstraintType.StartNoLaterThan;
        task.ConstraintDate = Monday.AddDays(6).AddHours(4); // Sunday noon.
        if (assignments) document.Assignments.Add(task, document.Resources.AddWork("Engineer"));
        var result = document.CalculateSchedule(new ProjectScheduleOptions { CalculateAssignments = assignments }); var scheduled = Assert.Single(result.Tasks);
        Assert.Equal(assignments ? Monday.AddDays(7) : Monday.AddDays(4).AddHours(9), scheduled.Start);
        Assert.Equal(Monday.AddDays(7).AddHours(9), scheduled.Finish);
        Assert.Equal(480m, document.Calendar!.WorkingMinutesBetween(scheduled.Start, scheduled.Finish));
        Assert.True(scheduled.Start <= task.ConstraintDate || document.Calendar.WorkingMinutesBetween(task.ConstraintDate.Value, scheduled.Start) == 0);
        if (assignments) { var assignment = Assert.Single(result.Assignments); Assert.Equal(scheduled.Start, assignment.Start); Assert.Equal(scheduled.Finish, assignment.Finish); }
        result.Report.ThrowIfErrors();
    }
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ForwardFinishNoEarlierThanFindsAPlanAfterNonworkingTime(bool assignments) {
        using var document = Standard();
        var task = document.Tasks.Add("Constrained"); task.Duration = ProjectDuration.WorkingDays(1);
        task.ConstraintType = ProjectConstraintType.FinishNoEarlierThan;
        task.ConstraintDate = Monday.AddDays(6).AddHours(4); // Sunday noon.
        if (assignments) document.Assignments.Add(task, document.Resources.AddWork("Engineer"));
        var result = document.CalculateSchedule(new ProjectScheduleOptions { CalculateAssignments = assignments }); var scheduled = Assert.Single(result.Tasks);
        Assert.True(scheduled.Finish >= task.ConstraintDate);
        Assert.Equal(480m, document.Calendar!.WorkingMinutesBetween(scheduled.Start, scheduled.Finish));
        if (assignments) { var assignment = Assert.Single(result.Assignments); Assert.Equal(scheduled.Start, assignment.Start); Assert.Equal(scheduled.Finish, assignment.Finish); }
        result.Report.ThrowIfErrors();
    }
    [Fact]
    public void LocalDependencyCannotBeMarkedAsCrossProject() {
        using var document = ProjectDocument.Create();
        var predecessor = document.Tasks.Add("Predecessor");
        var successor = document.Tasks.Add("Successor");
        var link = document.Dependencies.Add(predecessor, successor);
        link.CrossProject = true;
        var report = document.Validate();
        Assert.Contains(report.Diagnostics, diagnostic => diagnostic.Code == "PROJECT_CROSS_PROJECT_REFERENCE" && diagnostic.Severity == OfficeDiagnosticSeverity.Error);
        using var output = new MemoryStream();
        Assert.Throws<InvalidDataException>(() => document.Save(output));
        Assert.Empty(output.ToArray());
    }
    [Fact]
    public void CyclesAndConflictingManualDatesBlockApplication() {
        using var document = Standard();
        var a = document.Tasks.Add("A"); a.Duration = ProjectDuration.WorkingDays(2);
        var b = document.Tasks.Add("B"); b.Duration = ProjectDuration.WorkingDays(1); b.IsManual = true; b.Start = Monday; b.Finish = Monday.AddHours(9);
        document.Dependencies.Add(a, b);
        var result = document.CalculateSchedule(); Assert.True(result.Report.HasErrors);
        var revision = document.Revision; Assert.Throws<InvalidDataException>(() => document.ApplySchedule(result)); Assert.Equal(revision, document.Revision);
        document.Dependencies.Add(b, a); result = document.CalculateSchedule();
        Assert.Contains(result.Report.Diagnostics, d => d.Code == "PROJECT_DEPENDENCY_CYCLE");
    }
    [Theory]
    [InlineData("<IgnoreResourceCalendar>1</IgnoreResourceCalendar>")]
    [InlineData("<ExternalTask>1</ExternalTask>")]
    public void UnsupportedRetainedTaskSchedulingInputsBlockApply(string extra) {
        using var original = Standard(); var authored = original.Tasks.Add("A"); authored.Duration = ProjectDuration.WorkingDays(1); authored.RemainingDuration = authored.Duration;
        var xml = System.Xml.Linq.XDocument.Parse(original.ToXml()); var ns = xml.Root!.Name.Namespace;
        var task = xml.Root.Element(ns + "Tasks")!.Element(ns + "Task")!;
        var field = System.Xml.Linq.XElement.Parse(extra); field.Name = ns + field.Name.LocalName; task.Add(field);
        using var document = ProjectDocument.Parse(xml.ToString()); var revision = document.Revision;
        var result = document.CalculateSchedule();
        Assert.Contains(result.Report.Diagnostics, d => d.Code == "PROJECT_TASK_SCHEDULING_PROFILE");
        Assert.Throws<InvalidDataException>(() => document.ApplySchedule(result)); Assert.Equal(revision, document.Revision);
    }
    [Fact]
    public void ImportedAssignmentDatesCannotSilentlyOverrideAnAppliedTaskSchedule() {
        using var document = ProjectDocument.Load(ProjectNativeTests.Fixture("delivery.xml"));
        document.Tasks.GetByUid(2).Duration = ProjectDuration.WorkingDays(4);
        long revision = document.Revision; var result = document.CalculateSchedule();
        Assert.NotEmpty(result.Tasks);
        Assert.Contains(result.Report.Diagnostics, d => d.Code == "PROJECT_ASSIGNMENT_DATE_RECALCULATION_REQUIRED");
        Assert.Throws<InvalidDataException>(() => document.ApplySchedule(result)); Assert.Equal(revision, document.Revision);
    }
    [Fact]
    public void ApplyingAuthoredDatesInitializesAssignmentEndpointsAndRemainingDurationWithoutChangingAmounts() {
        using var document = Standard(); document.Settings.ScheduleFromStart = null;
        var task = document.Tasks.Add("Assigned"); task.Duration = ProjectDuration.WorkingDays(2);
        var assignment = document.Assignments.Add(task, document.Resources.AddWork("Engineer"), ProjectUnits.Percent(50));
        assignment.Work = ProjectWork.Hours(8); assignment.Cost = 1000;
        document.Recalculate();
        Assert.True(document.Settings.ScheduleFromStart); Assert.Equal(task.Duration, task.RemainingDuration);
        Assert.Equal(task.Start, assignment.Start); Assert.Equal(task.Finish, assignment.Finish);
        Assert.Equal(480, assignment.Work?.Minutes); Assert.Equal(1000, assignment.Cost);
        Assert.False(document.IsScheduleStale); Assert.True(document.AreWorkCostTotalsStale);
        using var reloaded = ProjectDocument.Parse(document.ToXml());
        Assert.Equal(assignment.Start, reloaded.Assignments[0].Start); Assert.Equal(assignment.Finish, reloaded.Assignments[0].Finish);
    }
    [Fact]
    public void CalendarKindsCannotCreateAnAmbiguousTaskCalendarOnExport() {
        using var document = Standard();
        var invalidBase = document.Calendars.Add("Invalid base"); invalidBase.BaseCalendar = document.Calendar;
        Assert.Contains(document.Validate().Diagnostics, d => d.Code == "PROJECT_CALENDAR_KIND");
        invalidBase.IsBaseCalendar = false;
        var task = document.Tasks.Add("Task"); task.Duration = ProjectDuration.WorkingDays(1); task.Calendar = invalidBase;
        Assert.Contains(document.CalculateSchedule().Report.Diagnostics, d => d.Code == "PROJECT_TASK_CALENDAR_KIND");
        Assert.Throws<InvalidDataException>(() => document.ToXml());
        task.Calendar = null; document.Resources.AddWork("Engineer").Calendar = invalidBase;
        document.Validate().ThrowIfErrors();
    }
    [Fact]
    public void TaskCalendarClassificationUsesTheBaseReferenceWhenTheFlagIsAbsent() {
        using var document = Standard();
        var derived = document.Calendars.Add("Resource calendar", document.Calendar!); derived.IsBaseCalendar = null;
        var task = document.Tasks.Add("Task"); task.Calendar = derived;
        document.Resources.AddWork("Engineer").Calendar = derived;
        Assert.Contains(document.Validate().Diagnostics, diagnostic => diagnostic.Code == "PROJECT_TASK_CALENDAR_KIND"
            && diagnostic.Severity == OfficeDiagnosticSeverity.Error);
        var options = new ProjectSaveOptions { Format = ProjectFileFormat.Mpp14, LossPolicy = OfficeLossPolicy.Report };
        Assert.Contains(document.AssessSave(options).Diagnostics, diagnostic => diagnostic.Code == "PROJECT_TASK_CALENDAR_KIND");
        Assert.Throws<InvalidDataException>(() => document.Save(new MemoryStream(), options));
    }
}
