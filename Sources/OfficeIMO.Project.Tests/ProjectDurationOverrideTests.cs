namespace OfficeIMO.Project.Tests;

public sealed class ProjectDurationOverrideTests {
    private static ProjectDocument Load(string name) =>
        ProjectDocument.Load(Path.Combine(AppContext.BaseDirectory, "Fixtures", "Project2024Materials", name + ".xml"));

    [Fact]
    public void ResizingStartedTasksMatchesDesktopWithoutReplacingDatedActuals() {
        using var source = Load("Started");
        using var expected = Load("Resized");
        var actuals = source.Assignments.Select(a => a.TimephasedData.Single(i => i.Type == ProjectTimephasedType.AssignmentActualWork)).ToArray();
        var original = source.ToXml();
        var overrides = new Dictionary<int, ProjectDuration>();
        foreach (int uid in new[] { 1, 2, 3, 4 }) overrides[uid] = ProjectDuration.WorkingDays(uid <= 2 ? 1 : 3);
        var options = new ProjectScheduleOptions { CalculateAssignments = true, TaskDurationOverrides = overrides, ExplainDates = true };
        var proposal = source.CalculateSchedule(options);
        proposal.Report.ThrowIfErrors();
        Assert.Equal(original, source.ToXml());
        overrides.Clear();
        source.ApplySchedule(proposal);
        foreach (var task in source.Tasks) {
            var reference = expected.Tasks.GetByUid(task.Uid);
            Assert.Equal((reference.Start, reference.Finish, reference.PercentComplete, reference.Cost),
                (task.Start, task.Finish, task.PercentComplete, task.Cost));
        }
        foreach (var assignment in source.Assignments) {
            var reference = expected.Assignments.Single(a => a.Uid == assignment.Uid);
            Assert.Equal((reference.Start, reference.Finish, reference.Work, reference.RemainingWork, reference.Cost,
                reference.ActualCost, reference.PercentWorkComplete), (assignment.Start, assignment.Finish, assignment.Work,
                assignment.RemainingWork, assignment.Cost, assignment.ActualCost, assignment.PercentWorkComplete));
            var decision = proposal.Tasks.Single(t => t.TaskUid == assignment.Task!.Uid).Decisions.Single(d => d.AssignmentUid == assignment.Uid);
            Assert.Equal((reference.Start, reference.Finish), (decision.Start, decision.Finish));
            var actual = assignment.TimephasedData.Single(i => i.Type == ProjectTimephasedType.AssignmentActualWork);
            Assert.Contains(actual, actuals);
            var prior = reference.TimephasedData.Single(i => i.Type == ProjectTimephasedType.AssignmentActualWork);
            Assert.Equal((prior.Start, prior.Finish, prior.Value), (actual.Start, actual.Finish, actual.Value));
        }
        var repeated = source.CalculateSchedule(options);
        repeated.Report.ThrowIfErrors();
        Assert.Equal(new decimal?[] { 3, 3, 3, 9 }, repeated.Assignments.Where(a => a.MaterialQuantity.HasValue).Select(a => a.MaterialQuantity));
    }

    [Fact]
    public void AScheduledNewPlanTakesANewDurationAndMovesItsSuccessor() {
        using var project = ProjectDocument.Create();
        project.Settings.StartDate = new DateTime(2026, 10, 5, 8, 0, 0);
        project.Calendar = project.Calendars.AddStandardWorkingWeek();
        var engineer = project.Resources.AddWork("Engineer");
        engineer.StandardRate = 100m;
        var build = project.Tasks.Add("Build");
        build.Duration = ProjectDuration.WorkingDays(2);
        var test = project.Tasks.Add("Test");
        test.Duration = ProjectDuration.WorkingDays(1);
        project.Dependencies.Add(build, test);
        project.Assignments.Add(build, engineer, ProjectUnits.Percent(50));
        project.Recalculate(new ProjectScheduleOptions { CalculateAssignments = true });

        project.Recalculate(new ProjectScheduleOptions {
            CalculateAssignments = true,
            TaskDurationOverrides = new Dictionary<int, ProjectDuration> { [build.Uid] = ProjectDuration.WorkingDays(4) }
        });

        Assert.Equal(ProjectDuration.WorkingDays(4), build.Duration);
        Assert.Equal(16m, build.Work!.Value.TotalHours);
        Assert.Equal(1600m, build.Cost);
        Assert.Equal(new DateTime(2026, 10, 9, 8, 0, 0), test.Start);
    }

    [Fact]
    public void ScenarioAppliesDurationOnlyToTheSelectedTaskInTheSecondPass() {
        using var source = Load("Started");
        var options = new ProjectScheduleOptions {
            CalculateAssignments = true,
            TaskDurationOverrides = new Dictionary<int, ProjectDuration> { [2] = ProjectDuration.WorkingDays(1) }
        };
        var impact = source.PreviewScenario(_ => { }, options);
        var change = Assert.Single(impact.Changes, c => c.TaskUid != 0);
        Assert.Equal(2, change.TaskUid);
        Assert.Equal(-830m, change.CostChange);
        Assert.Equal(TimeSpan.FromDays(-1), change.FinishChange);
        Assert.Empty(impact.Edits);
        Assert.Equal(1660m, source.Tasks.GetByUid(2).Cost);
    }

    [Fact]
    public void UnevenConsumptionCannotBeFlattenedByADurationOverride() {
        using var source = Load("Started");
        var parts = source.Assignments.Single(a => a.Uid == 6);
        var curve = parts.TimephasedData.Where(i => i.Type == ProjectTimephasedType.AssignmentRemainingWork).ToArray();
        curve[0].Value = "PT2H";
        curve[1].Value = "PT2H30M";
        var proposal = source.CalculateSchedule(new ProjectScheduleOptions {
            CalculateAssignments = true,
            TaskDurationOverrides = new Dictionary<int, ProjectDuration> { [2] = ProjectDuration.WorkingDays(3) }
        });
        Assert.True(proposal.Report.HasErrors);
        Assert.Throws<InvalidDataException>(() => source.ApplySchedule(proposal));
        Assert.Equal("PT2H", curve[0].Value);
    }

    [Fact]
    public void CompetingDeliveryNamesKeepActualsAndReportTheSameConflictingField() {
        using var ancestor = Load("Started");
        using var local = Load("Started");
        using var incoming = Load("Started");
        local.Tasks.GetByUid(2).Name = "Order parts";
        incoming.Tasks.GetByUid(2).Name = "Confirm quantities";
        incoming.Tasks.GetByUid(3).Name = "Check inventory";
        var first = local.Compare(incoming).Select(d => d.Path).ToArray();
        Assert.Equal(2, first.Length);
        Assert.Equal(first, local.Compare(incoming).Select(d => d.Path));
        string original = local.ToXml();
        var conflict = Assert.Single(Assert.Throws<ProjectMergeConflictException>(() => local.Merge(ancestor, incoming)).Conflicts);
        Assert.Contains(conflict.Path, first);
        Assert.Equal("Order parts", conflict.Local);
        Assert.Equal("Confirm quantities", conflict.Incoming);
        Assert.Equal(original, local.ToXml());
        incoming.Tasks.GetByUid(2).Name = ancestor.Tasks.GetByUid(2).Name;
        using var merged = local.Merge(ancestor, incoming);
        Assert.Equal("Order parts", merged.Tasks.GetByUid(2).Name);
        Assert.Equal("Check inventory", merged.Tasks.GetByUid(3).Name);
        Assert.Equal(ancestor.Assignments.Select(a => a.ActualWork), merged.Assignments.Select(a => a.ActualWork));
        Assert.Single(local.Compare(merged));
    }

    [Theory]
    [InlineData(0, 8)]
    [InlineData(42, 8)]
    [InlineData(2, 4)]
    [InlineData(2, 3)]
    public void InvalidOverrideCannotReplaceActualsOrSilentlySkipATask(int uid, int hours) {
        using var source = Load("Started");
        string xml = source.ToXml();
        var result = source.CalculateSchedule(new ProjectScheduleOptions {
            CalculateAssignments = true,
            TaskDurationOverrides = new Dictionary<int, ProjectDuration> { [uid] = ProjectDuration.WorkingHours(hours) }
        });
        Assert.True(result.Report.HasErrors);
        Assert.Throws<InvalidDataException>(() => source.ApplySchedule(result));
        Assert.Equal(xml, source.ToXml());
    }
}
