namespace OfficeIMO.Project.Tests;

public sealed class ProjectAssignmentDelayTests {
    [Fact]
    public void PairedAssignmentsKeepIndividualWorkingDelaysThroughCalculationAndMpp14() {
        using var native = ProjectDocument.Load(ProjectNativeTests.Fixture("Staggered.mpp", "Project2024Contours"));
        using var xml = ProjectDocument.Load(ProjectNativeTests.Fixture("Staggered.xml", "Project2024Contours"));
        using var plan = ProjectDocument.Create().StartsOn(new DateTime(2026, 10, 5, 8, 0, 0)).StandardWorkingWeek();
        var engineer = plan.Resources.AddWork("Engineer");
        engineer.StandardRate = 125;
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
        plan.Save(output, new ProjectSaveOptions { Format = ProjectFileFormat.Mpp14 });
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
