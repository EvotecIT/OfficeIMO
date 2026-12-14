namespace OfficeIMO.Project.Tests;

public sealed class ProjectNativeProgressTests {
    [Theory]
    [InlineData(ProjectFileFormat.Mpp14)]
    [InlineData(ProjectFileFormat.Mpp12)]
    public void StrictSaveRetainsBaselineAlongsideActualAndRemainingWork(ProjectFileFormat format) {
        var start = new DateTime(2026, 10, 5, 8, 0, 0);
        using var plan = ProjectDocument.Create();
        plan.Calendar = plan.Calendars.AddStandardWorkingWeek();
        plan.Settings.StartDate = start;
        var task = plan.Tasks.Add("Install");
        task.Duration = ProjectDuration.WorkingDays(2);
        var owner = plan.Resources.AddWork("Owner");
        owner.StandardRate = 100;
        var assignment = plan.Assignments.Add(task, owner, ProjectUnits.Percent(100));
        var calculate = new ProjectScheduleOptions { CalculateAssignments = true };
        plan.CaptureBaseline(plan.Recalculate(calculate));
        assignment.Stop = task.Stop = start.AddHours(9);
        assignment.Resume = task.Resume = start.AddDays(1);
        assignment.ActualStart = task.ActualStart = start;
        assignment.ActualWork = task.ActualWork = ProjectWork.Hours(8);
        assignment.RemainingWork = task.RemainingWork = ProjectWork.Hours(8);
        task.PercentComplete = task.PercentWorkComplete = assignment.PercentWorkComplete = 50;
        task.ActualDuration = task.RemainingDuration = ProjectDuration.WorkingDays(1);
        foreach (var part in assignment.TimephasedData.Where(t => t.Type == ProjectTimephasedType.AssignmentRemainingWork).ToArray()) {
            if (part.Finish <= task.Stop) part.Type = ProjectTimephasedType.AssignmentActualWork;
            else if (part.Start < task.Resume) assignment.TimephasedData.Remove(part);
        }
        plan.Recalculate(calculate);
        using var output = new MemoryStream();
        plan.Save(output, new ProjectSaveOptions { Format = format });
        output.Position = 0;
        using var copy = ProjectDocument.Load(output);
        var saved = copy.Assignments.GetByUid(assignment.Uid);
        Assert.Equal(480m, saved.ActualWork!.Value.Minutes);
        Assert.Equal(480m, saved.RemainingWork!.Value.Minutes);
        Assert.Equal(960m, Assert.Single(saved.Baselines).Work!.Value.Minutes);
        Assert.Equal("PT16H0M0S", Assert.Single(saved.TimephasedData, t => t.Type == ProjectTimephasedType.AssignmentBaselineWork).Value);
        Assert.Equal("160000", Assert.Single(saved.TimephasedData, t => t.Type == ProjectTimephasedType.AssignmentBaselineCost).Value);
    }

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
                var expected = oracle.TimephasedData.Where(t => t.Type == (ProjectTimephasedType)kind).ToArray();
                var observed = assignment.TimephasedData.Where(t => t.Type == (ProjectTimephasedType)kind).ToArray();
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

    [Theory]
    [InlineData(ProjectFileFormat.Mpp9)]
    [InlineData(ProjectFileFormat.Mpt9)]
    public void Project2000PartialProgressRequiresFullUnitsAndPositiveRemainingWork(ProjectFileFormat format) {
        using var export = ProjectDocument.Load(ProjectNativeTests.Fixture("Progress.xml", "Project2024Progress"));
        var options = new ProjectSaveOptions { Format = format, LossPolicy = OfficeLossPolicy.Report };
        var report = export.AssessSave(options);
        using var output = new MemoryStream();
        export.Save(output, options);
        output.Position = 0;
        using var copy = ProjectDocument.Load(output);
        foreach (var source in export.Assignments) {
            var stored = copy.Assignments.GetByUid(source.Uid);
            bool unsupported = source.Units!.Value.Value != 1 || source.RemainingWork!.Value.Minutes == 0;
            Assert.Equal(unsupported, report.Diagnostics.Any(d => d.Code == "PROJECT_NATIVE_WORK_CURVE" &&
                d.Location == $"/Assignment[UID={source.Uid}]/Work"));
            if (unsupported) continue;
            Assert.Equal(source.Stop, stored.Stop);
            Assert.Equal(source.Resume, stored.Resume);
            Assert.Equal(source.PercentWorkComplete, stored.PercentWorkComplete);
            foreach (int kind in new[] { 1, 2 }) {
                var parts = source.TimephasedData.Where(t => t.Type == (ProjectTimephasedType)kind).ToArray();
                var actual = Assert.Single(stored.TimephasedData, t => t.Type == (ProjectTimephasedType)kind);
                Assert.Equal(parts.First().Start, actual.Start);
                Assert.Equal(parts.Last().Finish, actual.Finish);
                Assert.Equal(parts.Sum(t => System.Xml.XmlConvert.ToTimeSpan(t.Value!).Ticks),
                    System.Xml.XmlConvert.ToTimeSpan(actual.Value!).Ticks);
            }
        }
    }

    [Fact]
    public void BothProgressIntervalsCountTowardTheDocumentBudget() {
        string file = ProjectNativeTests.Fixture("Progress.mpp", "Project2024Progress");
        Assert.Equal("MaxTimephasedValues", Assert.Throws<OfficeLimitExceededException>(() => ProjectDocument.Load(file, new ProjectLoadOptions { MaxTimephasedValues = 10 })).LimitName);
        using var project = ProjectDocument.Load(file, new ProjectLoadOptions { MaxTimephasedValues = 11 });
        Assert.Equal(11, project.Assignments.Sum(a => a.TimephasedData.Count));
    }

    [Theory]
    [InlineData("Progress", ProjectFileFormat.Mpp14)]
    [InlineData("Progress12", ProjectFileFormat.Mpp12)]
    public void CreatedNativePlanPreservesProgressAndReportsInconsistentWork(string name, ProjectFileFormat format) {
        using var export = ProjectDocument.Load(ProjectNativeTests.Fixture(name + ".xml", "Project2024Progress"));
        using var output = new MemoryStream();
        export.Save(output, new ProjectSaveOptions { Format = format, LossPolicy = OfficeLossPolicy.Report });
        output.Position = 0;
        using var plan = ProjectDocument.Load(output);
        Assert.Equal(6, plan.Assignments.Count);
        foreach (var expected in export.Assignments) {
            var assignment = plan.Assignments.Single(a => a.Uid == expected.Uid);
            Assert.Equal(expected.Task!.PercentComplete, assignment.Task!.PercentComplete);
            Assert.Equal(expected.ActualWork, assignment.ActualWork);
            Assert.Equal(expected.RemainingWork, assignment.RemainingWork);
            if (expected.RemainingWork!.Value.Minutes > 0) {
                var interval = Assert.Single(assignment.TimephasedData, t => t.Type == ProjectTimephasedType.AssignmentRemainingWork);
                Assert.Equal(expected.Resume, interval.Start);
                Assert.Equal(expected.Finish, interval.Finish);
                Assert.Equal(expected.RemainingWork.Value.Minutes,
                    (decimal)System.Xml.XmlConvert.ToTimeSpan(interval.Value!).TotalMinutes);
            } else Assert.DoesNotContain(assignment.TimephasedData, t => t.Type == ProjectTimephasedType.AssignmentRemainingWork);
            Assert.Equal(expected.PercentWorkComplete, assignment.PercentWorkComplete);
            Assert.Equal(expected.Stop, assignment.Stop);
            Assert.Equal(expected.Resume, assignment.Resume);
            Assert.Equal(expected.ActualWork!.Value.Minutes,
                (decimal)System.Xml.XmlConvert.ToTimeSpan(assignment.TimephasedData.Single(t => t.Type == ProjectTimephasedType.AssignmentActualWork).Value!).TotalMinutes);
        }
        var first = export.Assignments.First();
        first.TimephasedData.First().Value = "PT1H0M0S";
        Assert.Contains(export.AssessSave(new ProjectSaveOptions { Format = format }).Diagnostics, d =>
            d.Code == "PROJECT_NATIVE_FIELD_LOSS" && d.Location == $"/Assignment[UID={first.Uid}]/Timephased[0]/Value");
    }
}
