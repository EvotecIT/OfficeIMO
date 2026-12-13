namespace OfficeIMO.Project.Tests;

public sealed class ProjectAssignmentDelayTests {
    [Theory]
    [InlineData(ProjectFileFormat.Mpp14)]
    [InlineData(ProjectFileFormat.Mpp12)]
    public void FlatIntervalsOutsideTaskDatesAreNotReportedAsPreserved(ProjectFileFormat format) {
        using var plan = ProjectDocument.Create();
        plan.Settings.StartDate = new DateTime(2026, 10, 5, 8, 0, 0);
        plan.Calendar = plan.Calendars.AddStandardWorkingWeek();
        var task = plan.Tasks.Add("Install");
        task.Duration = ProjectDuration.WorkingHours(4);
        var owner = plan.Resources.AddWork("Owner");
        owner.StandardRate = 100;
        var assignment = plan.Assignments.Add(task, owner, ProjectUnits.Percent(100));
        plan.Recalculate(new ProjectScheduleOptions { CalculateAssignments = true });
        Assert.NotEmpty(assignment.TimephasedData);
        task.Finish = assignment.Finish!.Value.AddHours(-1);
        var report = plan.AssessSave(new ProjectSaveOptions { Format = format });
        Assert.Contains(report.Diagnostics, d => d.Code == "PROJECT_NATIVE_WORK_CURVE");
    }

    [Theory]
    [InlineData("Site", ProjectFileFormat.Mpp14)]
    [InlineData("Site12", ProjectFileFormat.Mpp12)]
    public void SiteCalendarOverrideUsesTheSameWorkingTimeForCalculationAndNativeSave(string name, ProjectFileFormat format) {
        using var native = ProjectDocument.Load(ProjectNativeTests.Fixture(name + ".mpp", "Project2024Contours"));
        using var xml = ProjectDocument.Load(ProjectNativeTests.Fixture(name + ".xml", "Project2024Contours"));
        using var plan = ProjectDocument.Create();
        plan.Settings.StartDate = new DateTime(2026, 10, 5, 8, 0, 0);
        plan.Calendar = plan.Calendars.AddStandardWorkingWeek();
        var engineer = plan.Resources.AddWork("Engineer");
        engineer.StandardRate = 125;
        engineer.Calendar = plan.Calendars.Add("Engineer", plan.Calendar);
        var away = engineer.Calendar.Exceptions.Add();
        away.Name = "Out of office";
        away.FromDate = new DateTime(2026, 10, 6);
        away.ToDate = new DateTime(2026, 10, 6, 23, 59, 0);
        away.IsWorking = false;
        Assert.Contains(native.CalculateSchedule().Report.Diagnostics,
            d => d.Code == "PROJECT_NATIVE_RESOURCE_CALENDAR_PROFILE" && d.Location == "/Task[UID=2]/IgnoreResourceCalendar");
        var site = plan.Calendars.AddStandardWorkingWeek("Site");
        foreach (bool ignore in new[] { false, true }) {
            var task = plan.Tasks.Add("Site " + ignore);
            task.Duration = ProjectDuration.WorkingDays(3);
            task.Calendar = site;
            task.IgnoreResourceCalendar = ignore;
            plan.Assignments.Add(task, engineer, ProjectUnits.Percent(100));
        }
        var options = new ProjectScheduleOptions { CalculateAssignments = true };
        plan.Recalculate(options);
        using var output = new MemoryStream();
        plan.Save(output, new ProjectSaveOptions { Format = format });
        using var copy = ProjectDocument.Load(new MemoryStream(output.ToArray()));
        copy.Recalculate(options);
        foreach (int uid in new[] { 1, 2 }) {
            var expected = xml.Tasks.GetByUid(uid);
            foreach (var document in new[] { native, copy }) {
                var task = document.Tasks.GetByUid(uid);
                Assert.Equal(expected.IgnoreResourceCalendar, task.IgnoreResourceCalendar);
                Assert.Equal(expected.Finish, task.Finish);
                Assert.Equal(expected.Work, task.Work);
                Assert.Equal(expected.FreeSlackMinutes, task.FreeSlackMinutes);
            }
        }
        Assert.Equal(480m, copy.Tasks.GetByUid(2).TotalSlackMinutes);
    }

    [Theory]
    [InlineData("Staggered", ProjectFileFormat.Mpp14)]
    [InlineData("Staggered12", ProjectFileFormat.Mpp12)]
    public void PairedAssignmentsKeepIndividualWorkingDelaysThroughCalculationAndNativeSave(string name, ProjectFileFormat format) {
        using var native = ProjectDocument.Load(ProjectNativeTests.Fixture(name + ".mpp", "Project2024Contours"));
        using var xml = ProjectDocument.Load(ProjectNativeTests.Fixture(name + ".xml", "Project2024Contours"));
        using var plan = ProjectDocument.Create();
        plan.Settings.StartDate = new DateTime(2026, 10, 5, 8, 0, 0);
        plan.Calendar = plan.Calendars.AddStandardWorkingWeek();
        var engineer = plan.Resources.AddWork("Engineer");
        engineer.StandardRate = 125;
        var projection = native.CalculateSchedule();
        Assert.True(projection.Report.HasErrors);
        Assert.Contains(projection.Report.Diagnostics,
            d => d.Code == "PROJECT_ASSIGNMENT_SCHEDULING_PROFILE" && d.Location == "/Task[UID=2]");
        var reviewer = plan.Resources.AddWork("Review");
        reviewer.StandardRate = 100;
        foreach (var delay in new[] { 0, 90, 480, 600 }) {
            var task = plan.Tasks.Add("Assignment delay " + delay);
            task.Duration = ProjectDuration.WorkingDays(2);
            plan.Assignments.Add(task, engineer, ProjectUnits.Percent(100));
            plan.Assignments.Add(task, reviewer, ProjectUnits.Percent(50)).DelayMinutes = delay;
        }
        plan.Recalculate(new ProjectScheduleOptions { CalculateAssignments = true });
        foreach (var assignment in plan.Assignments)
            Assert.Equal(assignment.Start, assignment.TimephasedData.First().Start);
        using var output = new MemoryStream();
        plan.Save(output, new ProjectSaveOptions { Format = format });
        using var copy = ProjectDocument.Load(new MemoryStream(output.ToArray()));
        var delayed = copy.Assignments.GetByUid(4);
        delayed.DelayMinutes = 60;
        Assert.Contains(copy.AssessSave().Diagnostics, d => d.Code == "PROJECT_NATIVE_ASSIGNMENT_DELAY" && d.Location == "/Assignment[UID=4]/DelayMinutes");
        copy.Recalculate(new ProjectScheduleOptions { CalculateAssignments = true });
        Assert.False(copy.AssessSave().HasLoss);
        Assert.Equal(new DateTime(2026, 10, 5, 9, 0, 0), delayed.Start);
        delayed.DelayMinutes = 90;
        copy.Recalculate(new ProjectScheduleOptions { CalculateAssignments = true });
        Assert.Equal(8, xml.Assignments.Count);
        foreach (var document in new[] { native, copy }) {
            foreach (var expected in xml.Assignments) {
                var item = document.Assignments.Single(a => a.Task!.Name == expected.Task!.Name && a.Resource!.Name == expected.Resource!.Name);
                Assert.Equal(expected.DelayMinutes, item.DelayMinutes ?? 0m);
                Assert.Equal(expected.Start, item.Start);
                Assert.Equal(expected.Finish, item.Finish);
                Assert.Equal(expected.Work, item.Work);
                Assert.Equal(expected.Cost, item.Cost);
                Assert.Equal(item.Start, item.TimephasedData.First().Start);
            }
        }
    }
}
