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

        Assert.Equal(ProjectNativeEditProfile.WeeklyAssignments, document.Inspect().NativeEditProfile);
        var impact = document.PreviewDependencyLag(link, ProjectDuration.WorkingDays(1));
        Assert.False(document.IsModified);
        Assert.Equal(At(beforeDay, 17), impact.AfterRestriction.PredecessorFinish);
        Assert.Equal(480m, impact.AfterRestriction.WorkingLagMinutes);
        Assert.Equal(At(afterDay, 17), impact.AfterRestriction.EarliestSuccessorStart);
        var planned = Assert.Single(impact.After.Assignments);
        Assert.Equal(1920m, planned.Work.Minutes);
        Assert.Null(planned.Cost);
        Assert.Null(planned.ActualCost);
        Assert.Empty(planned.Costs);
        Assert.All(impact.After.Tasks, task => {
            Assert.Null(task.Calculation!.Cost);
            Assert.Null(task.Calculation.ActualCost);
        });
        Assert.DoesNotContain(planned.Intervals, part => part.IsActual || part.Start.Date == At(8, 0));
        Assert.Equal(0m, Assert.Single(impact.After.Tasks, task => task.TaskUid == link.Successor.Uid).TotalSlackMinutes);
        using var unchanged = new MemoryStream();
        document.Save(unchanged);
        Assert.Equal(source, unchanged.ToArray());

        document.ApplyDependencyLag(impact);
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
    public void LagPreviewRejectsAnOrdinarySummaryThatWouldNeedNewDates() {
        using var document = ProjectDocument.Load(ProjectNativeTests.Fixture("flat-with-summary-before.mpp", "Project2024WeeklyUpdate"));
        var link = Assert.Single(document.Dependencies);
        var summary = document.Tasks.GetByUid(1);
        Assert.Equal(summary, link.Predecessor!.Parent);
        Assert.Equal(summary, link.Successor.Parent);
        Assert.Single(Assert.Single(document.Assignments, a => a.Resource != null).TimephasedData);

        Assert.Throws<NotSupportedException>(() => document.PreviewDependencyLag(link, ProjectDuration.WorkingDays(1)));
        Assert.False(document.IsModified);
        Assert.Equal(At(9, 17), summary.Finish);
    }

    [Fact]
    public void EditingTheModelAfterPreviewCannotAuthorizeAStrictNativeLagSave() {
        using var document = ProjectDocument.Load(ProjectNativeTests.Fixture("split-before.mpp", "Project2024WeeklyUpdate"));
        var link = Assert.Single(document.Dependencies);
        var lag = ProjectDuration.WorkingDays(1);
        var impact = document.PreviewDependencyLag(link, lag);

        link.Lag = lag;

        Assert.Throws<InvalidOperationException>(() => document.ApplyDependencyLag(impact));
        Assert.Equal(At(12, 17), link.Successor.Finish);
        Assert.True(document.AssessSave().HasLoss);
        using var output = new MemoryStream();
        Assert.ThrowsAny<InvalidOperationException>(() => document.Save(output));
        Assert.Equal(0L, output.Length);
    }

    private static DateTime At(int day, int hour) => new DateTime(2026, 10, day, hour, 0, 0);
    private static (DateTime?, DateTime?, string?) Interval(ProjectTimephasedValue item) => (item.Start, item.Finish, item.Value);
}
