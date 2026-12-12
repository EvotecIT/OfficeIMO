namespace OfficeIMO.Project.Tests;

public sealed class ProjectStoredViewTests {
    [Fact]
    public void StoredViewRetainsUndatedTasksAndDoesNotInventCalculations() {
        using var project = ProjectDocument.Create();
        var task = project.Tasks.Add("Scheduled elsewhere");
        task.Start = new DateTime(2026, 12, 14, 8, 0, 0);
        task.Finish = task.Start.Value.AddHours(5);
        task.Cost = 72;
        task.Work = ProjectWork.Hours(3);
        var pending = project.Tasks.Add("Pending");
        long revision = project.Revision;
        var view = project.CreateStoredView();
        Assert.Equal(revision, project.Revision);
        Assert.Equal(2, view.Rows.Count);
        Assert.Equal(task.Start, view.Rows[0].Start);
        Assert.Equal(task.Finish, view.Rows[0].Finish);
        Assert.Equal(72m, view.Rows[0].Cost);
        Assert.Equal(3m, view.Rows[0].WorkHours);
        Assert.Empty(view.Rows[0].BucketWorkHours);
        Assert.Null(view.Rows[1].Start);
        Assert.Null(view.Rows[1].Finish);
        pending.Name = "Edited";
        Assert.Equal("Pending", view.Rows[1].Name);
        Assert.NotEmpty(view.Render());
        Assert.Throws<ArgumentException>(() => project.CreateStoredView(new ProjectViewOptions { Kind = ProjectViewKind.ResourceUsage }));
        Assert.Throws<InvalidOperationException>(() => project.CreateStoredView(new ProjectViewOptions { MaxRows = 1 }));
    }
}
