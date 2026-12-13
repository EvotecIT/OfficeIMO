namespace OfficeIMO.Project.Tests;

public sealed class ProjectNativeWeeklyUpdateTests {
    [Theory]
    [InlineData("flat", 9, 12, 1)]
    [InlineData("split", 12, 13, 2)]
    public void StrictLagUpdateMatchesProducerDatesAndRetainsWorkAndBaseline(string shape, int beforeDay, int afterDay, int partCount) {
        string path = ProjectNativeTests.Fixture(shape + "-before.mpp", "Project2024WeeklyUpdate");
        byte[] source = File.ReadAllBytes(path);
        using var document = ProjectDocument.Load(path);
        var link = Assert.Single(document.Dependencies);
        var assignment = Assert.Single(document.Assignments, a => a.Resource != null);
        var parts = assignment.TimephasedData.ToArray();
        Assert.Equal(partCount, parts.Length);
        Assert.Equal(At(5, 8), parts[0].Start);
        Assert.Equal(At(beforeDay, 17), parts[parts.Length - 1].Finish);
        if (partCount == 2) {
            Assert.Equal(At(5, 17), parts[0].Finish);
            Assert.Equal(At(7, 8), parts[1].Start);
        }

        Assert.Equal(ProjectNativeEditSupport.PreserveSource, document.Inspect().NativeEditSupport);
        var impact = document.PreviewScenario(copy => copy.Dependencies[0].Lag = ProjectDuration.WorkingDays(1), new ProjectScheduleOptions());
        Assert.False(document.IsModified);
        var milestone = Assert.Single(impact.Changes, change => change.TaskUid == link.Successor.Uid);
        Assert.Equal((At(beforeDay, 17), At(afterDay, 17)), (milestone.Before!.Finish, milestone.After!.Finish));
        using var unchanged = new MemoryStream();
        document.Save(unchanged);
        Assert.Equal(source, unchanged.ToArray());

        link.Lag = ProjectDuration.WorkingDays(2);
        document.Recalculate().Report.ThrowIfErrors();
        link.Lag = ProjectDuration.WorkingDays(1);
        var applied = document.Recalculate();
        applied.Report.ThrowIfErrors();
        document.ApplySchedule(applied);
        Assert.False(document.AssessSave().HasLoss);
        using var edited = new MemoryStream();
        document.Save(edited);
        using var reopened = ProjectDocument.Load(new MemoryStream(edited.ToArray()));
        var savedLink = Assert.Single(reopened.Dependencies);
        Assert.Equal(ProjectDuration.WorkingDays(1), savedLink.Lag);
        Assert.Equal(At(afterDay, 17), savedLink.Successor.Start);
        Assert.Equal(At(afterDay, 17), savedLink.Successor.Finish);
        Assert.Equal(0m, savedLink.Successor.FreeSlackMinutes);
        Assert.Equal(At(beforeDay, 17), Assert.Single(savedLink.Successor.Baselines, b => b.Number == 0).Finish);
        var savedAssignment = Assert.Single(reopened.Assignments, a => a.Resource != null);
        Assert.Equal(1920m, savedAssignment.Work?.Minutes);
        Assert.Equal(0m, savedAssignment.ActualWork?.Minutes);
        Assert.Equal(assignment.Cost, savedAssignment.Cost);
        Assert.Equal(1920m, Assert.Single(savedAssignment.Baselines, b => b.Number == 0).Work?.Minutes);
        Assert.Equal(parts.Select(Interval), savedAssignment.TimephasedData.Select(Interval));
        Assert.Equal(source, File.ReadAllBytes(path));
    }

    [Fact]
    public void AnUnsupportedPlanShapeReportsLossInsteadOfSavingALagItCannotSchedule() {
        using var document = ProjectDocument.Load(ProjectNativeTests.Fixture("flat-with-summary-before.mpp", "Project2024WeeklyUpdate"));
        Assert.Single(document.Dependencies).Lag = ProjectDuration.WorkingDays(1);
        var error = Assert.Throws<InvalidDataException>(() => document.Recalculate());
        Assert.Contains("PROJECT_ASSIGNMENT_DATE_RECALCULATION_REQUIRED", error.Message);
        AssertStrictSaveFails(document);
    }

    [Fact]
    public void ALagEditThatWasNotRecalculatedReportsLoss() {
        using var document = ProjectDocument.Load(ProjectNativeTests.Fixture("split-before.mpp", "Project2024WeeklyUpdate"));
        var link = Assert.Single(document.Dependencies);
        link.Lag = ProjectDuration.WorkingDays(1);
        Assert.Equal(At(12, 17), link.Successor.Finish);
        AssertStrictSaveFails(document);
    }

    [Fact]
    public void APartialDayLagExplainsWhyItCannotUseTheStoredWork() {
        using var document = ProjectDocument.Load(ProjectNativeTests.Fixture("split-before.mpp", "Project2024WeeklyUpdate"));
        Assert.Single(document.Dependencies).Lag = new ProjectDuration(0.5m, ProjectDurationUnit.Day);
        Assert.Contains(document.CalculateSchedule().Report.Diagnostics, d => d.Code == "PROJECT_NATIVE_LAG_CHANGE");
    }

    private static void AssertStrictSaveFails(ProjectDocument document) {
        Assert.True(document.AssessSave().HasLoss);
        using var output = new MemoryStream();
        Assert.ThrowsAny<InvalidOperationException>(() => document.Save(output));
        Assert.Equal(0L, output.Length);
    }

    private static DateTime At(int day, int hour) => new DateTime(2026, 10, day, hour, 0, 0);
    private static (DateTime?, DateTime?, string?) Interval(ProjectTimephasedValue item) => (item.Start, item.Finish, item.Value);
}
