using OfficeIMO.Core.Internal;

namespace OfficeIMO.Project.Tests;

public sealed class ProjectNativeContourTests {
    [Theory]
    [InlineData(ProjectFileFormat.Mpp9)]
    [InlineData(ProjectFileFormat.Mpt9)]
    [InlineData(ProjectFileFormat.Mpp12)]
    [InlineData(ProjectFileFormat.Mpt12)]
    [InlineData(ProjectFileFormat.Mpp14)]
    [InlineData(ProjectFileFormat.Mpt14)]
    public void ScalarProgressWithoutDatedWorkWarnsBeforeProjectCanDiscardIt(ProjectFileFormat format) {
        using var project = ProjectDocument.Create();
        project.Settings.StartDate = new DateTime(2026, 10, 5, 8, 0, 0);
        project.Calendar = project.Calendars.AddStandardWorkingWeek();
        var task = project.Tasks.Add("Design");
        task.Start = project.Settings.StartDate;
        task.Finish = task.Start!.Value.AddHours(9);
        task.Duration = ProjectDuration.WorkingDays(1);
        var assignment = project.Assignments.Add(task, project.Resources.AddWork("Engineer"));
        assignment.Start = task.Start;
        assignment.Finish = task.Finish;
        assignment.Work = ProjectWork.Hours(8);
        assignment.ActualWork = ProjectWork.Hours(2);
        var options = new ProjectSaveOptions { Format = format };
        var report = project.AssessSave(options);
        Assert.Contains(report.Diagnostics, d => d.Code == "PROJECT_NATIVE_WORK_CURVE" &&
            d.Location == "/Assignment[UID=1]/Work" && d.LossKind != OfficeConversionLossKind.None);
        using var target = new MemoryStream();
        target.WriteByte(42);
        Assert.Throws<OfficeConversionException>(() => project.Save(target, options));
        Assert.Equal(new byte[] { 42 }, target.ToArray());
    }

    [Theory]
    [InlineData(ProjectFileFormat.Mpp12)]
    [InlineData(ProjectFileFormat.Mpp14)]
    [InlineData(ProjectFileFormat.Mpp9)]
    [InlineData(ProjectFileFormat.Mpt9)]
    public void FlatTotalsMatchingTheShiftCreateDatedWorkWithoutScheduling(ProjectFileFormat format) {
        using var project = ProjectNativeAuthoringTests.Create();
        var assignment = project.Assignments.Single();
        assignment.ActualWork = ProjectWork.Hours(0);
        if (format is ProjectFileFormat.Mpp9 or ProjectFileFormat.Mpt9)
            project.Calendar!.Exceptions.Single().Name = null;
        var options = new ProjectSaveOptions { Format = format };
        using var output = new MemoryStream();
        project.Save(output, options);
        Assert.Empty(assignment.TimephasedData);
        output.Position = 0;
        using var copy = ProjectDocument.Load(output);
        var interval = Assert.Single(copy.Assignments.Single().TimephasedData);
        Assert.Equal(ProjectTimephasedType.AssignmentRemainingWork, interval.Type);
        Assert.Equal(assignment.Start, interval.Start);
        Assert.Equal(assignment.Finish, interval.Finish);
        Assert.Equal("PT8H0M0S", interval.Value);

        assignment.Finish = assignment.Finish!.Value.AddMinutes(-1);
        Assert.Contains(project.AssessSave(options).Diagnostics, d => d.Code == "PROJECT_NATIVE_WORK_CURVE");
    }

    private static string Fixture(string extension, string name = "Contour") => ProjectNativeTests.Fixture(name + "." + extension, "Project2024Contours");

    [Theory]
    [InlineData(ProjectFileFormat.Mpp12)]
    [InlineData(ProjectFileFormat.Mpt12)]
    public void Project2007FlatAssignmentsKeepTheProducerWorkAndScheduleOnStrictCreation(ProjectFileFormat format) {
        var path = Fixture("mpp", "Flat12");
        using var source = ProjectDocument.Load(path);
        using var xml = ProjectDocument.Load(Fixture("xml", "Flat12"));
        Assert.Equal("MaxTimephasedValues", Assert.Throws<OfficeLimitExceededException>(() => ProjectDocument.Load(path, new ProjectLoadOptions { MaxTimephasedValues = 1 })).LimitName);
        using var project = ProjectDocument.Create();
        project.Settings.StartDate = new DateTime(2026, 10, 5, 8, 0, 0);
        project.Calendar = project.Calendars.AddStandardWorkingWeek();
        var engineer = project.Resources.AddWork("Engineer");
        engineer.StandardRate = 125;
        foreach (int percent in new[] { 50, 100 }) {
            var task = project.Tasks.Add("Flat " + percent);
            task.Duration = ProjectDuration.WorkingDays(5);
            project.Assignments.Add(task, engineer, ProjectUnits.Percent(percent));
        }
        project.Recalculate(new ProjectScheduleOptions { CalculateAssignments = true });
        var options = new ProjectSaveOptions { Format = format };
        using var output = new MemoryStream();
        project.Save(output, options);
        output.Position = 0;
        using var copy = format == ProjectFileFormat.Mpt12 ? ProjectDocument.CreateFromTemplate(output) : ProjectDocument.Load(output);
        Assert.Equal(ProjectNativeEditSupport.Rebuild, copy.Inspect().NativeEditSupport);
        Assert.Equal(ProjectNativeEditSupport.PreserveSource, source.Inspect().NativeEditSupport);
        Assert.False(copy.Settings.ExternallyEdited);
        Assert.Equal(2, copy.Assignments.Count);
        foreach (var assignment in copy.Assignments) {
            var original = source.Assignments.Single(a => a.Task!.Name == assignment.Task!.Name);
            var expected = xml.Assignments.GetByUid(original.Uid);
            Assert.Equal(expected.Work, assignment.Work);
            Assert.Equal(expected.Cost, assignment.Cost);
            Assert.Equal(expected.Units, assignment.Units);
            Assert.Equal(expected.Task!.TotalSlackMinutes, assignment.Task!.TotalSlackMinutes);
            Assert.Equal(0, assignment.PercentWorkComplete);
            var stored = Assert.Single(original.TimephasedData);
            var interval = Assert.Single(assignment.TimephasedData);
            Assert.Equal((stored.Start, stored.Finish, stored.Value), (interval.Start, interval.Finish, interval.Value));
            Assert.Equal(expected.Start, interval.Start);
            Assert.Equal(expected.Finish, interval.Finish);
            Assert.Equal(expected.TimephasedData.Where(t => t.Type == ProjectTimephasedType.AssignmentRemainingWork).Sum(t => System.Xml.XmlConvert.ToTimeSpan(t.Value!).Ticks),
                System.Xml.XmlConvert.ToTimeSpan(interval.Value!).Ticks);
        }
        var review = copy.Tasks.Add("Review");
        review.Duration = ProjectDuration.WorkingDays(1);
        copy.Dependencies.Add(copy.Tasks.GetByUid(1), review);
        copy.Recalculate(new ProjectScheduleOptions { CalculateAssignments = true });
        using var updated = new MemoryStream();
        copy.Save(updated);
        updated.Position = 0;
        using var revised = ProjectDocument.Load(updated);
        Assert.Equal(ProjectFileFormat.Mpp12, revised.Inspect().DefaultSaveFormat);
        Assert.Equal(new DateTime(2026, 10, 12, 8, 0, 0), revised.Tasks.GetByUid(review.Uid).Start);
        Assert.Equal(480m, revised.Tasks.GetByUid(2).TotalSlackMinutes);
        Assert.Equal(2, revised.Assignments.Count);
        Assert.Contains(revised.AssessSave(new ProjectSaveOptions { Format = ProjectFileFormat.Mpp14 }).Diagnostics,
            d => d.Code == "PROJECT_NATIVE_GENERATION_LOSS");

        var bytes = output.ToArray();
        bytes[8] = 1;
        using var altered = ProjectDocument.Load(new MemoryStream(bytes));
        Assert.Equal(ProjectNativeEditSupport.PreserveSource, altered.Inspect().NativeEditSupport);
        altered.Tasks.Add("Foreign");
        Assert.Contains(altered.AssessSave().Diagnostics, d => d.Code == "PROJECT_NATIVE_STRUCTURAL_OPAQUE");

        project.Assignments.First().WorkContour = ProjectWorkContour.FrontLoaded;
        Assert.Contains(project.AssessSave(options).Diagnostics, d => d.Code == "PROJECT_NATIVE_FIELD_LOSS" &&
            d.Location!.EndsWith("/WorkContour", StringComparison.Ordinal));
    }

    [Theory]
    [InlineData("Split")]
    [InlineData("Split12")]
    public void InterruptedWorkPreservesEachGapAndHalfTimeAllocation(string name) {
        var path = Fixture("mpp", name);
        using var native = ProjectDocument.Load(path, new ProjectLoadOptions { MaxTimephasedValues = 12 });
        using var xml = ProjectDocument.Load(Fixture("xml", name));
        Assert.Equal(4, native.Assignments.Count);
        foreach (var assignment in native.Assignments) {
            var expected = xml.Assignments.GetByUid(assignment.Uid);
            Assert.Equal(ProjectWorkContour.Custom, assignment.WorkContour);
            var intervals = assignment.TimephasedData.ToArray();
            Assert.Equal(expected.Start, intervals.First().Start);
            Assert.Equal(expected.Finish, intervals.Last().Finish);
            // XML also emits a zero-work Saturday to Monday row for the regular weekend.
            var gaps = expected.TimephasedData.Where(t => t.Type == ProjectTimephasedType.AssignmentRemainingWork && t.Start!.Value.DayOfWeek != DayOfWeek.Saturday &&
                System.Xml.XmlConvert.ToTimeSpan(t.Value!) == TimeSpan.Zero).ToArray();
            Assert.Equal(gaps.Length + 1, intervals.Length);
            for (int i = 0; i < gaps.Length; i++)
                Assert.Equal(gaps[i].Finish, intervals[i + 1].Start);
            Assert.Equal(expected.Work!.Value.Minutes, intervals.Sum(t => (decimal)System.Xml.XmlConvert.ToTimeSpan(t.Value!).TotalMinutes));
        }
        var three = native.Assignments.Single(a => a.Task!.Name == "Split 3").TimephasedData;
        Assert.Equal(new DateTime(2026, 10, 9, 10, 0, 0), three[2].Finish);
        Assert.Equal(new DateTime(2026, 10, 12, 10, 0, 0), three[3].Start);
        Assert.Equal("MaxTimephasedValues", Assert.Throws<OfficeLimitExceededException>(() => ProjectDocument.Load(path, new ProjectLoadOptions { MaxTimephasedValues = 11 })).LimitName);
    }

    [Theory]
    [InlineData("Split", ProjectFileFormat.Mpp14)]
    [InlineData("Split12", ProjectFileFormat.Mpp12)]
    public void CalculatedSplitsRoundTripAtFullAndHalfAllocation(string name, ProjectFileFormat format) {
        using var source = ProjectDocument.Load(Fixture("mpp", name));
        using var plan = ProjectDocument.Create();
        plan.Settings.StartDate = new DateTime(2026, 10, 5, 8, 0, 0);
        plan.Calendar = plan.Calendars.AddStandardWorkingWeek();
        var engineer = plan.Resources.AddWork("Engineer");
        engineer.StandardRate = 125;
        foreach (var original in source.Assignments) {
            var task = plan.Tasks.Add(original.Task!.Name!);
            task.Duration = original.Task.Duration;
            var assignment = plan.Assignments.Add(task, engineer, original.Units!.Value);
            assignment.WorkContour = ProjectWorkContour.Custom;
            assignment.Work = assignment.RemainingWork = original.Work;
            foreach (var part in original.TimephasedData) {
                var interval = assignment.TimephasedData.Add();
                interval.Uid = assignment.Uid;
                interval.Type = ProjectTimephasedType.AssignmentRemainingWork;
                interval.Start = part.Start;
                interval.Finish = part.Finish;
                interval.Value = part.Value;
            }
        }
        plan.Recalculate(new ProjectScheduleOptions { CalculateAssignments = true });
        using var output = new MemoryStream();
        plan.Save(output, new ProjectSaveOptions { Format = format });
        using var copy = ProjectDocument.Load(new MemoryStream(output.ToArray()));
        Assert.Equal(4, copy.Assignments.Count);
        foreach (var assignment in copy.Assignments) {
            var expected = source.Assignments.Single(a => a.Task!.Name == assignment.Task!.Name);
            Assert.Equal(ProjectWorkContour.Custom, assignment.WorkContour);
            Assert.Equal(expected.Cost, assignment.Cost);
            Assert.Equal(expected.Task!.Duration, assignment.Task!.Duration);
            Assert.Equal(expected.TimephasedData.Select(t => (t.Start, t.Finish, t.Value)),
                assignment.TimephasedData.Select(t => (t.Start, t.Finish, t.Value)));
        }
    }

    [Theory]
    [InlineData("Contour12", 100)]
    [InlineData("Half12", 50)]
    [InlineData("Contour", 100)]
    [InlineData("Half", 50)]
    public void NamedContoursKeepProducerWorkAndSpansWithoutExpandingDays(string name, int percent) {
        var path = Fixture("mpp", name);
        using var native = ProjectDocument.Load(path);
        using var xml = ProjectDocument.Load(Fixture("xml", name));
        Assert.Equal(8, native.Assignments.Count);
        foreach (var expected in xml.Assignments) {
            var assignment = native.Assignments.GetByUid(expected.Uid);
            if (expected.WorkContour == ProjectWorkContour.Turtle) {
                Assert.Null(assignment.WorkContour);
                Assert.Empty(assignment.TimephasedData);
                continue;
            }
            Assert.Equal(expected.WorkContour, assignment.WorkContour);
            var intervals = assignment.TimephasedData.ToArray();
            Assert.InRange(intervals.Length, 1, 9);
            Assert.Equal(expected.Start, intervals.First().Start);
            Assert.Equal(expected.Finish, intervals.Last().Finish);
            Assert.All(intervals, interval => Assert.Equal(ProjectTimephasedType.AssignmentRemainingWork, interval.Type));
            Assert.Equal(expected.TimephasedData.Where(t => t.Type == ProjectTimephasedType.AssignmentRemainingWork).Sum(t => System.Xml.XmlConvert.ToTimeSpan(t.Value!).Ticks),
                intervals.Sum(t => System.Xml.XmlConvert.ToTimeSpan(t.Value!).Ticks));
        }
        var back = native.Assignments.GetByUid(4).TimephasedData;
        Assert.Equal(new[] { 40d, 60d, 100d, 400d, 600d, 1200d }.Select(minutes => minutes * percent / 100),
            back.Select(t => System.Xml.XmlConvert.ToTimeSpan(t.Value!).TotalMinutes));
        Assert.Equal(new DateTime(2026, 10, 5, 15, 40, 0), back.First().Finish);
        using var output = new MemoryStream();
        native.Save(output);
        Assert.Equal(File.ReadAllBytes(path), output.ToArray());
    }

    [Theory]
    [InlineData("Contour", 100, ProjectFileFormat.Mpp14)]
    [InlineData("Half", 50, ProjectFileFormat.Mpp14)]
    [InlineData("Contour12", 100, ProjectFileFormat.Mpp12)]
    [InlineData("Half12", 50, ProjectFileFormat.Mpp12)]
    public void CalculatedContoursWriteTheProducerAllocationAndExactCost(string name, int percent, ProjectFileFormat format) {
        using var project = ProjectDocument.Create();
        project.Settings.StartDate = new DateTime(2026, 10, 5, 8, 0, 0);
        project.Calendar = project.Calendars.AddStandardWorkingWeek();
        var engineer = project.Resources.AddWork("Engineer");
        engineer.StandardRate = 125;
        for (int id = 1; id <= 6; id++) {
            var task = project.Tasks.Add("Contour " + id);
            task.Duration = ProjectDuration.WorkingDays(5);
            project.Assignments.Add(task, engineer, ProjectUnits.Percent(percent)).WorkContour = (ProjectWorkContour)id;
        }
        project.Recalculate(new ProjectScheduleOptions { CalculateAssignments = true });
        Assert.All(project.Assignments, a => Assert.Equal(50m * percent, a.Cost));
        var options = new ProjectSaveOptions { Format = format };
        using var output = new MemoryStream();
        project.Save(output, options);
        using var copy = ProjectDocument.Load(new MemoryStream(output.ToArray()));
        using var reference = ProjectDocument.Load(Fixture("mpp", name));
        Assert.Equal(6, copy.Assignments.Count);
        foreach (var stored in copy.Assignments) {
            var expected = reference.Assignments.Single(a => a.Task!.Name == stored.Task!.Name);
            Assert.Equal(expected.Cost, stored.Cost);
            Assert.Equal(expected.WorkContour, stored.WorkContour);
            Assert.Equal(expected.TimephasedData.Select(t => (t.Start, t.Finish, t.Value)),
                stored.TimephasedData.Select(t => (t.Start, t.Finish, t.Value)));
        }
        Assert.Equal(ProjectNativeEditSupport.Rebuild, copy.Inspect().NativeEditSupport);
        copy.Recalculate(new ProjectScheduleOptions { CalculateAssignments = true });
        using var edited = new MemoryStream();
        copy.Save(edited);
        using var recalculated = ProjectDocument.Load(new MemoryStream(edited.ToArray()));
        foreach (var assignment in recalculated.Assignments) {
            var expected = reference.Assignments.Single(a => a.Task!.Name == assignment.Task!.Name);
            Assert.Equal(expected.WorkContour, assignment.WorkContour);
            Assert.Equal(expected.Cost, assignment.Cost);
            Assert.NotEmpty(assignment.TimephasedData);
            Assert.Equal(expected.TimephasedData.Select(t => (t.Start, t.Finish, t.Value)),
                assignment.TimephasedData.Select(t => (t.Start, t.Finish, t.Value)));
        }
        project.Assignments[0].TimephasedData[0].Value = "PT1M";
        Assert.True(project.AssessSave(options).HasLoss);
    }

    [Fact]
    public void ConflictingSegmentPreservesOriginalBytesAndDoesNotInventFlatWork() {
        var bytes = File.ReadAllBytes(Fixture("mpp"));
        Assert.True(OfficeCompoundFileReader.TryRead(bytes, out OfficeCompoundFile? file, out var error), error);
        const string prefix = "   114/TBkndAssn/";
        var metadata = file!.Streams[prefix + "VarMeta"];
        var data = (byte[])file.Streams[prefix + "Var2Data"].Clone();
        int entry = Enumerable.Range(0, (metadata.Length - 24) / 12).Select(i => 24 + i * 12)
            .Single(offset => BitConverter.ToInt32(metadata, offset) == 4 && BitConverter.ToUInt32(metadata, offset + 8) == 0x0f400031);
        int start = BitConverter.ToInt32(metadata, entry + 4) + 4;
        // The contour label, overall work and end date still agree. Only one cumulative amount differs.
        data[start + 44 + 28] ^= 1;
        var changed = OfficeCompoundFileWriter.Rewrite(file, new Dictionary<string, byte[]> { [prefix + "Var2Data"] = data });
        using var document = ProjectDocument.Load(new MemoryStream(changed));
        var assignment = document.Assignments.GetByUid(4);
        Assert.Null(assignment.WorkContour);
        Assert.Empty(assignment.TimephasedData);
        Assert.Equal(ProjectWorkContour.FrontLoaded, document.Assignments.GetByUid(6).WorkContour);
        using var saved = new MemoryStream();
        document.Save(saved);
        Assert.Equal(changed, saved.ToArray());
    }

    [Fact]
    public void ContoursCountTowardTheSharedTimephasedLimit() {
        Assert.Equal("MaxTimephasedValues", Assert.Throws<OfficeLimitExceededException>(() => ProjectDocument.Load(Fixture("mpp"), new ProjectLoadOptions { MaxTimephasedValues = 46 })).LimitName);
        using var project = ProjectDocument.Load(Fixture("mpp"), new ProjectLoadOptions { MaxTimephasedValues = 47 });
        Assert.Equal(47, project.Assignments.Sum(a => a.TimephasedData.Count));
    }
}
