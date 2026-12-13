namespace OfficeIMO.Project.Tests;

public sealed class ProjectNativeAccrualTests {
    [Theory]
    [InlineData(ProjectFileFormat.Mpp12)]
    [InlineData(ProjectFileFormat.Mpp14)]
    public void AccrualEarnedValueAndLevelingSurviveCreationAndEditing(ProjectFileFormat format) {
        using var project = ProjectDocument.Create();
        project.Settings.StartDate = new DateTime(2026, 10, 5, 8, 0, 0);
        project.Calendar = project.Calendars.AddStandardWorkingWeek();
        for (int i = 1; i <= 6; i++) {
            var task = project.Tasks.Add("Stage " + i);
            task.Duration = ProjectDuration.WorkingDays(1);
            task.FixedCost = 90;
            task.FixedCostAccrual = (ProjectCostAccrual)(1 + i % 3);
            task.LevelingCanSplit = i > 3;
            task.EarnedValueMethod = (ProjectEarnedValueMethod)(1 - i % 2);
            var resource = project.Resources.AddWork("Staff " + i);
            resource.AccrueAt = task.FixedCostAccrual;
            resource.CanLevel = i > 3;
        }
        project.Recalculate(new ProjectScheduleOptions { CalculateAssignments = true });
        var options = new ProjectSaveOptions { Format = format };
        using var copy = project.Clone(options);
        Verify(project, copy);
        foreach (var task in copy.Tasks) {
            var resource = copy.Resources.GetByUid(task.Uid);
            task.FixedCostAccrual = (ProjectCostAccrual)(1 + (task.Uid - 1) % 3);
            task.LevelingCanSplit = !task.LevelingCanSplit;
            task.EarnedValueMethod = (ProjectEarnedValueMethod)(task.Uid % 2);
            resource.AccrueAt = task.FixedCostAccrual;
            resource.CanLevel = !resource.CanLevel;
        }
        options.LossPolicy = OfficeLossPolicy.Report;
        using var edited = copy.Clone(options);
        Verify(copy, edited);

        static void Verify(ProjectDocument expected, ProjectDocument actual) {
            for (int i = 1; i <= 6; i++) {
                var before = expected.Tasks.GetByUid(i);
                var after = actual.Tasks.GetByUid(i);
                Assert.Equal(before.FixedCostAccrual, after.FixedCostAccrual);
                Assert.Equal(before.LevelingCanSplit, after.LevelingCanSplit);
                Assert.Equal(before.EarnedValueMethod, after.EarnedValueMethod);
                Assert.Equal(expected.Resources.GetByUid(i).AccrueAt, actual.Resources.GetByUid(i).AccrueAt);
                Assert.Equal(expected.Resources.GetByUid(i).CanLevel, actual.Resources.GetByUid(i).CanLevel);
            }
        }
    }
}
