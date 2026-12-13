namespace OfficeIMO.Project.Tests;

public sealed class ProjectScenarioTests {
    private static readonly DateTime Monday = new DateTime(2026, 10, 5, 8, 0, 0);

    [Fact]
    public void BackwardScheduleIncludesEarlyDateChangesEvenWhenSelectedDatesStayFixed() {
        using var project = ProjectDocument.Create();
        project.Calendar = project.Calendars.AddStandardWorkingWeek();
        project.Settings.ScheduleFromStart = false;
        project.Settings.FinishDate = Monday.AddDays(4).AddHours(9);
        project.Tasks.Add("Long").Duration = ProjectDuration.WorkingDays(3);
        var shortTask = project.Tasks.Add("Short");
        shortTask.Duration = ProjectDuration.WorkingDays(1);
        shortTask.ConstraintType = ProjectConstraintType.AsLateAsPossible;
        var preview = project.PreviewScenario(copy => copy.Tasks[0].Duration = ProjectDuration.WorkingDays(4));
        var change = preview.Changes.Single(c => c.TaskUid == shortTask.Uid);
        Assert.Equal(change.Before!.Finish, change.After!.Finish);
        Assert.Equal(change.Before.EarlyStart.AddDays(-1), change.After.EarlyStart);
    }

    private static ProjectDocument Create() {
        var document = ProjectDocument.Create();
        document.Settings.StartDate = Monday;
        document.Calendar = document.Calendars.AddStandardWorkingWeek();
        var engineer = document.Resources.AddWork("Engineer");
        engineer.StandardRate = 100;
        var first = document.Tasks.Add("Review");
        var second = document.Tasks.Add("Review");
        first.Duration = second.Duration = ProjectDuration.WorkingDays(1);
        document.Assignments.Add(first, engineer, ProjectUnits.Percent(100));
        document.Dependencies.Add(first, second);
        document.Tasks.Add("Parallel").Duration = ProjectDuration.WorkingDays(3);
        return document;
    }

    [Fact]
    public void ComparesCriticalityDatesAndCostsWithoutChangingTheSource() {
        using var project = Create();
        var original = project.ToXml(new ProjectSaveOptions { LossPolicy = OfficeLossPolicy.Report });
        long revision = project.Revision;
        int first = project.Tasks[0].Uid, second = project.Tasks[1].Uid;
        var preview = project.PreviewScenario(copy => {
            Assert.Null(copy.Tasks[0].RemainingDuration);
            var holiday = copy.Calendar!.Exceptions.Add();
            holiday.FromDate = holiday.ToDate = Monday.Date;
            holiday.IsWorking = false;
            copy.Resources[0].StandardRate = 125;
            copy.Dependencies[0].Lag = ProjectDuration.WorkingDays(1);
            var review = copy.Tasks.GetByUid(second);
            review.ConstraintType = ProjectConstraintType.StartNoEarlierThan;
            review.ConstraintDate = Monday.AddDays(4);
        });
        Assert.Equal(revision, preview.ModelRevision);
        var labor = preview.Changes.Single(t => t.TaskUid == first);
        Assert.Equal(800m, labor.Before!.Calculation!.Cost);
        Assert.Equal(200m, labor.CostChange);
        Assert.Equal(TimeSpan.FromDays(1), labor.FinishChange);
        var finish = preview.Changes.Single(t => t.TaskUid == second);
        Assert.False(finish.Before!.IsCritical);
        Assert.True(finish.After!.IsCritical);
        Assert.Equal(Monday.AddDays(4), finish.After.Start);
        Assert.Equal(TimeSpan.FromDays(3), finish.FinishChange);
        Assert.Equal(revision, project.Revision);
        Assert.Equal(original, project.ToXml(new ProjectSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
        Assert.Empty(project.PreviewScenario(_ => { }).Changes);
    }

    [Fact]
    public void DateOnlyImpactKeepsUnknownCostAndDistinguishesAdditionsAndRemovals() {
        using var project = Create();
        int removed = project.Tasks[2].Uid;
        var preview = project.PreviewScenario(copy => {
            copy.Tasks.Add("Parallel").Duration = ProjectDuration.WorkingDays(4);
            copy.Tasks.Remove(copy.Tasks.GetByUid(removed));
            copy.Dependencies[0].Lag = ProjectDuration.WorkingDays(1);
        }, new ProjectScheduleOptions());
        Assert.All(preview.Changes, change => Assert.Null(change.CostChange));
        Assert.Null(preview.Changes.Single(c => c.TaskUid == removed).After);
        Assert.Null(preview.Changes.Last().Before);
        Assert.Equal(TimeSpan.FromDays(1), preview.Changes.Single(c => c.TaskUid == project.Tasks[1].Uid).FinishChange);
    }

    [Fact]
    public void HealthReportUsesOneRevisionAndTheSelectedBaseline() {
        using var project = Create();
        var options = new ProjectScheduleOptions { CalculateAssignments = true };
        project.CaptureBaseline(project.CalculateSchedule(options), 3);
        var task = project.Tasks[0];
        task.Duration = ProjectDuration.WorkingDays(2);
        task.Deadline = Monday.AddHours(9);
        project.Assignments.Add(project.Tasks[2], project.Resources[0], ProjectUnits.Percent(100));
        var schedule = project.CalculateSchedule(options);
        var report = project.AnalyzeSchedule(schedule, baselineNumber: 3);
        Assert.Equal(task.Uid, Assert.Single(report.MissedDeadlines).TaskUid);
        Assert.Contains(report.CriticalTasks, t => t.TaskUid == task.Uid);
        Assert.Contains(report.Capacity.Overallocations, i => i.Start == Monday && i.ExcessUnits == 1m);
        var variance = report.BaselineVariances.Single(v => v.TaskUid == task.Uid);
        Assert.Equal(TimeSpan.FromDays(1), variance.FinishChange);
        Assert.Equal(480m, variance.WorkChangeMinutes);
        Assert.Equal(800m, variance.CostChange);
        Assert.Empty(project.AnalyzeSchedule(schedule).BaselineVariances);
        task.Deadline = null;
        Assert.Throws<InvalidOperationException>(() => project.AnalyzeSchedule(schedule));
        Assert.Single(report.MissedDeadlines);
    }

    [Fact]
    public void ScenarioDistinguishesModelEditsFromCalculatedImpact() {
        using var project = Create();
        var result = project.PreviewScenario(copy => copy.Tasks[0].Name = "Design");
        Assert.Empty(result.Changes);
        var rename = Assert.Single(result.Edits);
        Assert.Equal("Review", rename.Before);
        Assert.Equal("Design", rename.After);
        Assert.Empty(project.PreviewScenario(_ => { }).Edits);
    }

    [Fact]
    public void ErrorsAndCancellationDiscardTheWorkingCopy() {
        using var project = Create();
        string original = project.ToXml(new ProjectSaveOptions { LossPolicy = OfficeLossPolicy.Report });
        using var cancellation = new CancellationTokenSource();
        Assert.ThrowsAny<OperationCanceledException>(() => project.PreviewScenario(copy => {
            copy.Tasks[0].Name = "Changed";
            cancellation.Cancel();
        }, cancellationToken: cancellation.Token));
        Assert.Throws<InvalidDataException>(() => project.PreviewScenario(copy => {
            copy.Dependencies.Add(copy.Tasks[1], copy.Tasks[0]);
        }));
        Assert.Equal(original, project.ToXml(new ProjectSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
    }
}
