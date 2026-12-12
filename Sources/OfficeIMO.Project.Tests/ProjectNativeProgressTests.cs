namespace OfficeIMO.Project.Tests;

public sealed class ProjectNativeProgressTests {
    [Theory]
    [InlineData("Progress", "Project2024Progress", 6)]
    [InlineData("Progress12", "Project2024Progress", 6)]
    [InlineData("actuals", "Project2024", 1)]
    public void ActualAndRemainingWorkMatchApplicationIntervals(string name, string folder, int expectedCount) {
        string path = ProjectNativeTests.Fixture(name + ".mpp", folder);
        using var native = ProjectDocument.Load(path);
        using var export = ProjectDocument.Load(ProjectNativeTests.Fixture(name + ".xml", folder));
        var work = native.Assignments.Where(a => a.Resource?.Type == ProjectResourceType.Work && a.ActualWork?.Minutes > 0).ToArray();
        Assert.Equal(expectedCount, work.Length);
        foreach (var assignment in work) {
            var oracle = export.Assignments.Single(a => a.Task?.Uid == assignment.Task!.Uid && a.Resource?.Uid == assignment.Resource!.Uid);
            Assert.Equal(oracle.ActualStart, assignment.ActualStart);
            Assert.Equal(oracle.ActualFinish, assignment.ActualFinish);
            Assert.Equal(oracle.Stop, assignment.Stop);
            Assert.Equal(oracle.Resume, assignment.Resume);
            Assert.Equal(oracle.Task!.Stop, assignment.Task!.Stop);
            Assert.Equal(oracle.Task.Resume, assignment.Task.Resume);
            Assert.Equal(oracle.PercentWorkComplete, assignment.PercentWorkComplete);
            foreach (int kind in new[] { 1, 2 }) {
                var expected = oracle.TimephasedData.Where(t => t.Type == kind).ToArray();
                var observed = assignment.TimephasedData.Where(t => t.Type == kind).ToArray();
                if (expected.Length == 0) { Assert.Empty(observed); continue; }
                var interval = Assert.Single(observed);
                Assert.Equal(expected.First().Start, interval.Start);
                Assert.Equal(expected.Last().Finish, interval.Finish);
                Assert.Equal(expected.Sum(t => System.Xml.XmlConvert.ToTimeSpan(t.Value!).Ticks),
                    System.Xml.XmlConvert.ToTimeSpan(interval.Value!).Ticks);
            }
        }
        using var output = new MemoryStream();
        native.Save(output);
        Assert.Equal(File.ReadAllBytes(path), output.ToArray());
    }

    [Fact]
    public void BothProgressIntervalsCountTowardTheDocumentBudget() {
        string file = ProjectNativeTests.Fixture("Progress.mpp", "Project2024Progress");
        Assert.Throws<InvalidDataException>(() => ProjectDocument.Load(file, new ProjectLoadOptions { MaxTimephasedValues = 10 }));
        using var project = ProjectDocument.Load(file, new ProjectLoadOptions { MaxTimephasedValues = 11 });
        Assert.Equal(11, project.Assignments.Sum(a => a.TimephasedData.Count));
    }

    [Theory]
    [InlineData("Progress", ProjectFileFormat.Mpp14)]
    [InlineData("Progress12", ProjectFileFormat.Mpp12)]
    public void CreatedNativePlanPreservesProgressAndReportsInconsistentWork(string name, ProjectFileFormat format) {
        using var export = ProjectDocument.Load(ProjectNativeTests.Fixture(name + ".xml", "Project2024Progress"));
        using var output = new MemoryStream();
        export.Save(output, new ProjectSaveOptions { Format = format, AllowLoss = true });
        output.Position = 0;
        using var plan = ProjectDocument.Load(output);
        Assert.Equal(6, plan.Assignments.Count);
        foreach (var expected in export.Assignments) {
            var assignment = plan.Assignments.Single(a => a.Uid == expected.Uid);
            Assert.Equal(expected.Task!.PercentComplete, assignment.Task!.PercentComplete);
            Assert.Equal(expected.ActualWork, assignment.ActualWork);
            Assert.Equal(expected.RemainingWork, assignment.RemainingWork);
            Assert.Equal(expected.PercentWorkComplete, assignment.PercentWorkComplete);
            Assert.Equal(expected.Stop, assignment.Stop);
            Assert.Equal(expected.Resume, assignment.Resume);
            Assert.Equal(expected.ActualWork!.Value.Minutes,
                (decimal)System.Xml.XmlConvert.ToTimeSpan(assignment.TimephasedData.Single(t => t.Type == 2).Value!).TotalMinutes);
        }
        var first = export.Assignments.First();
        first.TimephasedData.First().Value = "PT1H0M0S";
        Assert.Contains(export.AssessSave(new ProjectSaveOptions { Format = format }).Diagnostics, d =>
            d.Code == "PROJECT_NATIVE_FIELD_LOSS" && d.Location == $"/Assignment[UID={first.Uid}]/Timephased[0]/Value");
    }
}
