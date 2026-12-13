namespace OfficeIMO.Project.Tests;

public sealed class ProjectDesktopOracleTests {
    [Fact]
    public void NativeAndXmlProjectionAgreeWithMicrosoftProjectTasksAndAssignment() {
        string path = Path.Combine(AppContext.BaseDirectory, "Fixtures", "DesktopOracle", "Workshop.mpp");
        using var native = ProjectDocument.Load(path);
        AssertWorkshop(native);
        var work = Assert.Single(native.Assignments, entry => entry.Resource?.Name == "Inventory clerk");
        var interval = Assert.Single(work.TimephasedData);
        Assert.Equal(ProjectTimephasedType.AssignmentRemainingWork, interval.Type);
        Assert.Equal(new DateTime(2026, 2, 3, 8, 0, 0), interval.Start);
        Assert.Equal(new DateTime(2026, 2, 3, 12, 0, 0), interval.Finish);
        Assert.Equal(TimeSpan.FromHours(2), System.Xml.XmlConvert.ToTimeSpan(interval.Value!));
        var inspection = native.Inspect();
        Assert.Equal(ProjectFileFormat.Mpp14, inspection.DefaultSaveFormat);
        Assert.Equal(2, inspection.TaskCount);
        Assert.Equal(1, inspection.ResourceCount);
        Assert.Equal(1, inspection.AssignmentCount);
        Assert.Equal(1, inspection.DependencyCount);
        Assert.False(native.IsModified);
        Assert.Contains(native.AssessSave(new ProjectSaveOptions { Format = ProjectFileFormat.Xml }).Diagnostics,
            diagnostic => diagnostic.Code == "PROJECT_NATIVE_RTF_NOTES_FORMATTING"
                && diagnostic.Location == "/Task[UID=2]/Notes" && diagnostic.LossKind != OfficeConversionLossKind.None);

        using var converted = ProjectDocument.Parse(native.ToXml(new ProjectSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
        AssertWorkshop(converted);
        Assert.Equal(ProjectFileFormat.Xml, converted.Inspect().DefaultSaveFormat);
        Assert.Null(converted.Inspect().NativeEditSupport);

        var phase = native.Tasks.AddSummary("Packing");
        phase.Children.Add("Seal boxes");
        Assert.Equal(2, inspection.TaskCount);
        var updated = native.Inspect();
        Assert.Equal(4, updated.TaskCount);
        Assert.Equal(1, updated.SummaryCount);
    }

    private static void AssertWorkshop(ProjectDocument project) {
        // Observations from a read-only reopen in Microsoft Project.
        Assert.Collection(project.AllTasks.Where(task => task.Uid != 0),
            count => {
                Assert.Equal(1, count.Uid);
                Assert.Equal("Count stock", count.Name);
                Assert.Equal(480m, ProjectTimeUnits.Minutes(Assert.IsType<ProjectDuration>(count.Duration), project.Settings));
                Assert.Equal(new DateTime(2026, 2, 2, 8, 0, 0), count.Start);
                Assert.Equal(new DateTime(2026, 2, 2, 17, 0, 0), count.Finish);
            },
            verify => {
                Assert.Equal(2, verify.Uid);
                Assert.Equal("Verify stock", verify.Name);
                Assert.Equal(240m, ProjectTimeUnits.Minutes(Assert.IsType<ProjectDuration>(verify.Duration), project.Settings));
                Assert.Equal(new DateTime(2026, 2, 3, 8, 0, 0), verify.Start);
                Assert.Equal(new DateTime(2026, 2, 3, 12, 0, 0), verify.Finish);
                Assert.Equal("Check birch and maple separately.", verify.Notes);
            });
        var dependency = Assert.Single(project.Dependencies);
        Assert.Equal(1, dependency.Predecessor?.Uid);
        Assert.Equal(2, dependency.Successor?.Uid);
        Assert.Equal(ProjectDependencyType.FinishToStart, dependency.Type);

        var assignment = Assert.Single(project.Assignments, entry => entry.Resource?.Name == "Inventory clerk");
        Assert.Equal(2, assignment.Task?.Uid);
        Assert.Equal(0.5m, assignment.Units?.Value);
    }
}
