namespace OfficeIMO.Project.Tests;

public sealed class ProjectScheduleDecisionTests {
    private static readonly DateTime Monday = new DateTime(2026, 10, 5, 8, 0, 0);

    [Fact]
    public void DistantDeadlineDoesNotExtendCalendarSearchBeyondTheSchedule() {
        using var project = ProjectDocument.Create();
        project.Settings.StartDate = Monday;
        project.Calendar = project.Calendars.AddStandardWorkingWeek();
        var task = project.Tasks.Add("Short");
        task.Duration = ProjectDuration.WorkingDays(1);
        task.Deadline = Monday.AddDays(60);
        var result = project.CalculateSchedule(new ProjectScheduleOptions { MaxCalendarDays = 30 });
        result.Report.ThrowIfErrors();
        var day = Assert.Single(result.Tasks);
        Assert.Equal(Monday.AddHours(9), day.Finish);
        Assert.Equal(0m, day.FreeSlackMinutes);
    }

    [Theory]
    [InlineData("delay", 7)]
    [InlineData("delayed-links", 7)]
    [InlineData("delay-types", 7)]
    [InlineData("delayfamily", 9)]
    [InlineData("delayfamily2", 10)]
    [InlineData("mixed", 11)]
    [InlineData("span", 19)]
    [InlineData("external", 13)]
    public void ScheduleInteractionsMatchProjectWithoutApplyingTheSchedule(string name, int count) {
        using var native = ProjectDocument.Load(ProjectNativeTests.Fixture(name + ".mpp", "Project2024Interactions"));
        using var expected = ProjectDocument.Load(ProjectNativeTests.Fixture(name + ".xml", "Project2024Interactions"));
        var revision = native.Revision;
        var schedule = native.CalculateSchedule(new ProjectScheduleOptions { RejectUnsupportedNativeTiming = true });
        schedule.Report.ThrowIfErrors();
        Assert.Equal(revision, native.Revision);
        Assert.Equal(count, schedule.Tasks.Count);
        foreach (var task in schedule.Tasks) {
            var stored = expected.Tasks.GetByUid(task.TaskUid);
            if (name.StartsWith("delay", StringComparison.Ordinal))
                Assert.Equal(stored.LevelingDelay, native.Tasks.GetByUid(task.TaskUid).LevelingDelay);
            Assert.Equal(stored.EarlyStart, task.EarlyStart);
            Assert.Equal(stored.EarlyFinish, task.EarlyFinish);
            Assert.Equal(stored.LateStart, task.LateStart);
            Assert.Equal(stored.LateFinish, task.LateFinish);
            Assert.Equal(stored.Start, task.Start);
            Assert.Equal(stored.Finish, task.Finish);
            Assert.Equal(stored.TotalSlackMinutes, task.TotalSlackMinutes);
            Assert.Equal(stored.FreeSlackMinutes, task.FreeSlackMinutes);
            Assert.Equal(stored.IsCritical, task.IsCritical);
        }
    }

    [Fact]
    public void ForwardDecisionsRetainTheCalculatedBoundsAssignmentsAndRollup() {
        using var project = ProjectDocument.Create();
        project.Calendar = project.Calendars.AddStandardWorkingWeek();
        project.Settings.StartDate = Monday.AddDays(-1);
        var phase = project.Tasks.AddSummary("Phase");
        var first = phase.Children.Add("Inspect");
        var last = phase.Children.Add("Approve");
        first.Duration = last.Duration = ProjectDuration.WorkingDays(1);
        var link = project.Dependencies.Add(first, last);
        link.Lag = ProjectDuration.WorkingDays(1);
        last.ConstraintType = ProjectConstraintType.StartNoEarlierThan;
        last.ConstraintDate = Monday.AddDays(3);
        last.LevelingDelay = ProjectDuration.WorkingDays(1);
        var resource = project.Resources.AddWork("Reviewer");
        var assignment = project.Assignments.Add(last, resource, ProjectUnits.Percent(100));
        var options = new ProjectScheduleOptions { CalculateAssignments = true };
        var original = project.CalculateSchedule(options);
        original.Report.ThrowIfErrors();
        Assert.All(original.Tasks, t => Assert.Empty(t.Decisions));
        options.ExplainDates = true;
        var schedule = project.CalculateSchedule(options);
        schedule.Report.ThrowIfErrors();
        Assert.Equal(original.Tasks.Select(t => (t.Start, t.Finish)), schedule.Tasks.Select(t => (t.Start, t.Finish)));
        Assert.Equal(project.Revision, schedule.ModelRevision);
        var start = schedule.Tasks.Single(t => t.TaskUid == first.Uid);
        Assert.Equal(Monday, start.Decisions.Single(d => d.Rule == ProjectScheduleRule.Calendar).Start);
        var finish = schedule.Tasks.Single(t => t.TaskUid == last.Uid);
        var bound = finish.Decisions.Single(d => d.Rule == ProjectScheduleRule.Dependency);
        Assert.Equal(first.Uid, bound.RelatedTaskUid);
        Assert.Equal(ProjectDependencyType.FinishToStart, bound.DependencyType);
        Assert.Equal(480m, bound.LagMinutes);
        var constraint = finish.Decisions.Single(d => d.Rule == ProjectScheduleRule.Constraint);
        Assert.Equal(last.ConstraintDate, constraint.Start);
        Assert.Equal(last.ConstraintType, constraint.Constraint);
        Assert.Equal(Monday.AddDays(3).AddHours(9), finish.Decisions.Single(d => d.Rule == ProjectScheduleRule.Leveling).Start);
        Assert.Equal(Monday.AddDays(4), finish.Decisions.Single(d => d.Rule == ProjectScheduleRule.Calendar).Start);
        Assert.Equal(Monday.AddDays(4), finish.Start);
        var span = finish.Decisions.Single(d => d.Rule == ProjectScheduleRule.Assignment);
        Assert.Equal(assignment.Uid, span.AssignmentUid);
        Assert.Equal(schedule.Assignments.Single().Finish, span.Finish);
        var children = schedule.Tasks.Single(t => t.IsSummary).Decisions;
        Assert.Equal(first.Uid, children.Single(d => d.Start.HasValue).RelatedTaskUid);
        Assert.Equal(last.Uid, children.Single(d => d.Finish.HasValue).RelatedTaskUid);
        link.Lag = ProjectDuration.WorkingDays(2);
        Assert.Equal(480m, bound.LagMinutes);
        Assert.Throws<InvalidOperationException>(() => project.ApplySchedule(schedule));
    }

    [Fact]
    public void BackwardDecisionsUseSuccessorsAndRetainTheDeclaredLagSign() {
        using var project = ProjectDocument.Create();
        project.Calendar = project.Calendars.AddStandardWorkingWeek();
        project.Settings.ScheduleFromStart = false;
        project.Settings.FinishDate = Monday.AddDays(4).AddHours(9);
        var first = project.Tasks.Add("Inspect");
        var last = project.Tasks.Add("Approve");
        first.Duration = last.Duration = ProjectDuration.WorkingDays(1);
        last.Deadline = Monday.AddDays(3).AddHours(9);
        project.Dependencies.Add(first, last).Lag = ProjectDuration.WorkingDays(1);
        var schedule = project.CalculateSchedule(new ProjectScheduleOptions { ExplainDates = true });
        schedule.Report.ThrowIfErrors();
        var bound = schedule.Tasks[0].Decisions.Single(d => d.Rule == ProjectScheduleRule.Dependency);
        Assert.Equal(last.Uid, bound.RelatedTaskUid);
        Assert.Null(bound.Start);
        Assert.Equal(480m, bound.LagMinutes);
        Assert.Equal(last.Deadline, schedule.Tasks[1].Decisions.Single(d => d.Rule == ProjectScheduleRule.Deadline).Finish);
        Assert.Equal(schedule.Tasks[0].Finish, schedule.Tasks[0].Decisions.Last().Finish);
    }
}
