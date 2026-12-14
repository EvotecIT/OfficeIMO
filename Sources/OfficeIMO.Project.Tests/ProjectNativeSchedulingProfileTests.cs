using OfficeIMO.Core.Internal;

namespace OfficeIMO.Project.Tests;

public sealed class ProjectNativeSchedulingProfileTests {
    [Fact]
    public void CompactionCannotRedistributeTaskCostAcrossAResourceBreak() {
        var start = new DateTime(2026, 10, 5, 11, 0, 0);
        using var plan = ProjectDocument.Create();
        plan.Calendar = plan.Calendars.AddStandardWorkingWeek();
        plan.Settings.StartDate = start;
        var task = plan.Tasks.Add("Install");
        task.Duration = ProjectDuration.WorkingHours(2);
        var owner = plan.Resources.AddWork("Owner");
        owner.StandardRate = 60;
        plan.Assignments.Add(task, owner, ProjectUnits.Percent(100));
        plan.CaptureBaseline(plan.Recalculate(new ProjectScheduleOptions { CalculateAssignments = true }));
        var options = new ProjectSaveOptions { Format = ProjectFileFormat.Mpp14 };
        Assert.False(plan.AssessSave(options).HasLoss);
        owner.Calendar = plan.Calendars.AddStandardWorkingWeek("Late lunch");
        owner.Calendar.WeekDays.Single(d => d.Day == DayOfWeek.Monday).WorkingTimes[1].From = TimeSpan.FromMinutes(810);
        Assert.Contains(plan.AssessSave(options).Diagnostics, d => d.Code == "PROJECT_NATIVE_FIELD_LOSS" &&
            d.Location!.StartsWith("/Task[UID=" + task.Uid + "]/Timephased", StringComparison.Ordinal));
    }

    [Fact]
    public void FractionalMinutesKeepAllBaselineIntervalsAfterReopeningAndAddingATask() {
        var duration = ProjectDuration.WorkingMinutes(16.1m);
        var calculate = new ProjectScheduleOptions { CalculateAssignments = true };
        var save = new ProjectSaveOptions { Format = ProjectFileFormat.Mpp14 };
        using var project = ProjectDocument.Create();
        project.Calendar = project.Calendars.AddStandardWorkingWeek();
        project.Settings.StartDate = new DateTime(2026, 10, 5, 8, 0, 0);
        var task = project.Tasks.Add("Install");
        task.Duration = duration;
        var engineer = project.Resources.AddWork("Engineer");
        engineer.StandardRate = 0;
        var assignment = project.Assignments.Add(task, engineer, ProjectUnits.Percent(50));
        project.CaptureBaseline(project.Recalculate(calculate));
        using var first = new MemoryStream();
        project.Save(first, save);
        first.Position = 0;
        using var edited = ProjectDocument.Load(first);
        Check(edited);
        edited.Tasks.Add("Review").Duration = duration;
        edited.Recalculate(calculate);
        using var second = new MemoryStream();
        edited.Save(second, save);
        second.Position = 0;
        using var reopened = ProjectDocument.Load(second);
        Check(reopened);

        void Check(ProjectDocument plan) {
            var end = new DateTime(2026, 10, 5, 8, 16, 6);
            foreach (var intervals in new[] { plan.Tasks.GetByUid(task.Uid).TimephasedData,
                         plan.Resources.GetByUid(engineer.Uid).TimephasedData,
                         plan.Assignments.GetByUid(assignment.Uid).TimephasedData }) {
                var pair = intervals.Where(t => t.Type > ProjectTimephasedType.AssignmentActualOvertimeWork).ToArray();
                Assert.Equal(new[] { "PT0H8M3S", "0" }, pair.Select(t => t.Value));
                Assert.All(pair, t => Assert.Equal(end, t.Finish));
            }
        }
    }


    [Fact]
    public void Project2007BaselineIntervalsMatchAllOwnersAndShareTheReadBudget() {
        string path = ProjectNativeTests.Fixture("Slots12.mpp", "Project2024BaselineCost");
        using var oracle = ProjectDocument.Load(ProjectNativeTests.Fixture("Slots12.xml", "Project2024BaselineCost"));
        // Eight owners with 11 pairs plus the three current work intervals.
        using var native = ProjectDocument.Load(path, new ProjectLoadOptions { MaxTimephasedValues = 179 });
        Assert.Equal("MaxTimephasedValues", Assert.Throws<OfficeLimitExceededException>(() => ProjectDocument.Load(path, new ProjectLoadOptions { MaxTimephasedValues = 178 })).LimitName);
        static object Interval(ProjectTimephasedValue t) => (t.Type, t.Start, t.Finish, t.Value);
        void Compare(IEnumerable<ProjectTimephasedValue> expected, IEnumerable<ProjectTimephasedValue> actual) =>
            Assert.Equal(expected.Where(t => t.Type > ProjectTimephasedType.AssignmentActualOvertimeWork).Select(Interval), actual.Where(t => t.Type > ProjectTimephasedType.AssignmentActualOvertimeWork).Select(Interval));
        foreach (var task in oracle.AllTasks)
            Compare(task.TimephasedData, native.Tasks.GetByUid(task.Uid).TimephasedData);
        foreach (var resource in oracle.Resources)
            Compare(resource.TimephasedData, native.Resources.GetByUid(resource.Uid).TimephasedData);
        foreach (var assignment in oracle.Assignments)
            Compare(assignment.TimephasedData, native.Assignments.GetByUid(assignment.Uid).TimephasedData);
    }

    [Fact]
    public void SummaryBaselineCanStartBeforeItsFirstAssignedWork() {
        using var oracle = ProjectDocument.Load(ProjectNativeTests.Fixture("summary.xml", "Project2024BaselineSummary"));
        using var desktop = ProjectDocument.Load(ProjectNativeTests.Fixture("summary.mpp", "Project2024BaselineSummary"));
        using var project = ProjectDocument.Create();
        project.Calendar = project.Calendars.AddStandardWorkingWeek();
        project.Settings.StartDate = new DateTime(2026, 10, 5, 8, 0, 0);
        var delivery = project.Tasks.AddSummary("Delivery");
        var design = delivery.Children.Add("Design");
        design.Duration = ProjectDuration.WorkingDays(3);
        var build = delivery.Children.Add("Build");
        build.Duration = ProjectDuration.WorkingDays(5);
        project.Dependencies.Add(design, build);
        var engineer = project.Resources.AddWork("Engineer");
        engineer.StandardRate = 125;
        project.Assignments.Add(build, engineer, ProjectUnits.Percent(50));
        project.CaptureBaseline(project.Recalculate(new ProjectScheduleOptions { CalculateAssignments = true }));
        using var output = new MemoryStream();
        project.Save(output, new ProjectSaveOptions { Format = ProjectFileFormat.Mpp14 });
        output.Position = 0;
        using var saved = ProjectDocument.Load(output);
        var expected = oracle.Tasks.GetByUid(1).TimephasedData.Select(Interval).ToArray();
        Assert.Equal(2, expected.Length);
        foreach (var source in new[] { desktop, saved }) {
            var task = source.Tasks.GetByUid(1);
            Assert.Equal(new DateTime(2026, 10, 5, 8, 0, 0), Assert.Single(task.Baselines).Start);
            Assert.Equal(expected, task.TimephasedData.Select(Interval));
        }
        static object Interval(ProjectTimephasedValue item) => (item.Type, item.Start, item.Finish, item.Value);
    }


    [Theory]
    [InlineData(125, "100000", ProjectFileFormat.Mpp14)]
    [InlineData(0, "0", ProjectFileFormat.Mpp14)]
    [InlineData(125, "100000", ProjectFileFormat.Mpp12)]
    [InlineData(0, "0", ProjectFileFormat.Mpp12)]
    public void StrictCaptureWritesAllElevenBaselineSlotsWithoutInvalidatingCurrentWork(int rate, string expectedCost, ProjectFileFormat format) {
        using var document = ProjectDocument.Create();
        document.Calendar = document.Calendars.AddStandardWorkingWeek();
        var start = new DateTime(2026, 10, 5, 8, 0, 0);
        document.Settings.StartDate = start;
        var task = document.Tasks.Add("Install");
        task.Duration = ProjectDuration.WorkingDays(2);
        var engineer = document.Resources.AddWork("Engineer");
        engineer.StandardRate = rate;
        var assignment = document.Assignments.Add(task, engineer, ProjectUnits.Percent(50));
        var calculate = new ProjectScheduleOptions { CalculateAssignments = true };
        document.Recalculate(calculate);
        for (int i = 0; i <= 10; i++) {
            if (i is 5 or 6) {
                engineer.StandardRate = i == 5 ? 150 : rate;
                document.Recalculate(calculate);
            }
            document.CaptureBaseline(document.CalculateSchedule(calculate), i);
        }
        Assert.False(document.IsScheduleStale);
        Assert.False(document.AreWorkCostTotalsStale);

        var save = new ProjectSaveOptions { Format = format };
        var first = assignment.TimephasedData.First(t => t.Type == ProjectTimephasedType.AssignmentBaselineWork);
        var original = first.Value;
        first.Value = "PT9H0M0S";
        Assert.True(document.AssessSave(save).HasLoss);
        first.Value = original;
        using var output = new MemoryStream();
        document.Save(output, save);
        output.Position = 0;
        using var saved = ProjectDocument.Load(output);
        Check(saved.Tasks.GetByUid(task.Uid).TimephasedData, 9, 18);
        var resource = saved.Resources.GetByUid(engineer.Uid);
        Assert.All(resource.Baselines, slot => { Assert.Null(slot.Start); Assert.Null(slot.Finish); });
        Check(resource.TimephasedData, 7, 20);
        Check(saved.Assignments.GetByUid(assignment.Uid).TimephasedData, 4, 16);

        var review = saved.Tasks.Add("Review");
        review.Duration = ProjectDuration.WorkingDays(1);
        saved.Recalculate(calculate);
        Assert.Equal(480m, review.TotalSlackMinutes);
        review.TotalSlackMinutes = 479;
        Assert.True(saved.AssessSave(save).HasLoss);
        review.TotalSlackMinutes = 480;
        using var edited = new MemoryStream();
        saved.Save(edited, save);
        edited.Position = 0;
        using var reopened = ProjectDocument.Load(edited);
        Assert.Equal(480m, reopened.Tasks.GetByUid(review.Uid).TotalSlackMinutes);
        Check(reopened.Tasks.GetByUid(task.Uid).TimephasedData, 9, 18);
        Check(reopened.Resources.GetByUid(engineer.Uid).TimephasedData, 7, 20);
        Check(reopened.Assignments.GetByUid(assignment.Uid).TimephasedData, 4, 16);

        void Check(IEnumerable<ProjectTimephasedValue> values, int firstType, int numberedType) {
            var intervals = values.Where(t => t.Type > ProjectTimephasedType.AssignmentActualOvertimeWork).ToDictionary(t => t.Type!.Value);
            Assert.Equal(22, intervals.Count);
            for (int i = 0; i <= 10; i++) {
                int work = i == 0 ? firstType : numberedType + (i - 1) * 6;
                Assert.Equal("PT8H0M0S", intervals[(ProjectTimephasedType)work].Value);
                Assert.Equal(i == 5 ? "120000" : expectedCost, intervals[(ProjectTimephasedType)(work + 1)].Value);
            }
            Assert.All(intervals.Values, item => {
                Assert.Equal(start, item.Start);
                Assert.Equal(start.AddHours(33), item.Finish);
            });
        }
    }


    [Fact]
    public void SingleSpanBaselinePairsMatchTheProducerAndShareTheIntervalBudget() {
        string path = ProjectNativeTests.Fixture("rich-fields.mpp", "Project2024Semantics");
        using var oracle = ProjectDocument.Load(ProjectNativeTests.Fixture("rich-fields.xml", "Project2024Semantics"));
        using var native = ProjectDocument.Load(path, new ProjectLoadOptions { MaxTimephasedValues = 111 });
        var expected = oracle.Assignments.GetByUid(4).TimephasedData.Where(t => t.Type > ProjectTimephasedType.AssignmentActualOvertimeWork).ToArray();
        Assert.Equal(22, expected.Length);
        var actual = native.Assignments.GetByUid(4).TimephasedData;
        Assert.Equal(expected.Select(Interval), actual.Where(t => t.Type > ProjectTimephasedType.AssignmentActualOvertimeWork).Select(Interval));
        Assert.Single(actual, t => t.Type == ProjectTimephasedType.AssignmentRemainingWork);
        foreach (int uid in new[] { 0, 1, 3 })
            Assert.Equal(oracle.Tasks.GetByUid(uid).TimephasedData.Select(Interval), native.Tasks.GetByUid(uid).TimephasedData.Select(Interval));
        Assert.Equal(oracle.Resources.GetByUid(1).TimephasedData.Select(Interval), native.Resources.GetByUid(1).TimephasedData.Select(Interval));
        Assert.Equal("MaxTimephasedValues", Assert.Throws<OfficeLimitExceededException>(() => ProjectDocument.Load(path, new ProjectLoadOptions { MaxTimephasedValues = 110 })).LimitName);

        native.Tasks.GetByUid(3).Name = "Review build";
        using var output = new MemoryStream();
        native.Save(output);
        using var saved = ProjectDocument.Load(new MemoryStream(output.ToArray()));
        Assert.Equal(expected.Select(Interval), saved.Assignments.GetByUid(4).TimephasedData.Where(t => t.Type > ProjectTimephasedType.AssignmentActualOvertimeWork).Select(Interval));

        static object Interval(ProjectTimephasedValue item) => (item.Type, item.Uid, item.Unit, item.Start, item.Finish, item.Value);
    }

    [Fact]
    public void ConflictingBaselineWorkBoundaryKeepsBothRecordsOpaque() {
        var file = File.ReadAllBytes(ProjectNativeTests.Fixture("delivery.mpp"));
        Assert.True(OfficeCompoundFileReader.TryRead(file, out OfficeCompoundFile? compound, out var error), error);
        const string prefix = "   114/TBkndAssn/";
        var metadata = compound!.Streams[prefix + "VarMeta"];
        int entry = Enumerable.Range(0, (metadata.Length - 24) / 12).Select(i => 24 + i * 12)
            .Single(offset => BitConverter.ToInt32(metadata, offset) == 4 && BitConverter.ToUInt32(metadata, offset + 8) == 0x0f400034);
        var bytes = (byte[])compound.Streams[prefix + "Var2Data"].Clone();
        bytes[BitConverter.ToInt32(metadata, entry + 4) + 4 + 44] ^= 1;
        var changed = OfficeCompoundFileWriter.Rewrite(compound, new Dictionary<string, byte[]> { [prefix + "Var2Data"] = bytes });
        using var document = ProjectDocument.Load(new MemoryStream(changed));
        var assignment = document.Assignments.GetByUid(4);
        Assert.Equal(2400m, Assert.Single(assignment.Baselines).Work?.Minutes);
        Assert.Equal(ProjectTimephasedType.AssignmentRemainingWork, Assert.Single(assignment.TimephasedData).Type);
        using var output = new MemoryStream();
        document.Save(output);
        Assert.Equal(changed, output.ToArray());
    }

    [Fact]
    public void StrictDateCalculationMatchesFlatProducerDatesWithoutChangingSourceBytes() {
        string path = ProjectNativeTests.Fixture("delivery.mpp");
        var sourceBytes = File.ReadAllBytes(path);
        using var native = ProjectDocument.Load(path);
        using var producerXml = ProjectDocument.Load(ProjectNativeTests.Fixture("delivery.xml"));

        var result = native.CalculateSchedule(new ProjectScheduleOptions { RejectUnsupportedNativeTiming = true });

        result.Report.ThrowIfErrors();
        var scheduled = Assert.Single(result.Tasks, task => task.TaskUid == 3);
        var expected = producerXml.Tasks.GetByUid(scheduled.TaskUid);
        Assert.Equal(expected.Start, scheduled.Start);
        Assert.Equal(expected.Finish, scheduled.Finish);
        Assert.DoesNotContain(result.Report.Diagnostics, item => item.Code == "PROJECT_NATIVE_SCHEDULE_PROJECTION");
        var assignments = native.CalculateSchedule(new ProjectScheduleOptions { CalculateAssignments = true, RejectUnsupportedNativeTiming = true });
        Assert.Contains(assignments.Report.Diagnostics, item => item.Code == "PROJECT_NATIVE_ASSIGNMENT_PROFILE" && item.Severity == OfficeDiagnosticSeverity.Error);
        Assert.Empty(assignments.Assignments);
        Assert.False(native.IsModified);
        using var output = new MemoryStream();
        native.Save(output);
        Assert.Equal(sourceBytes, output.ToArray());
    }

    [Fact]
    public void StrictDatesReportAnUnqualifiedProducerCurveEvenWhenReadWarningsAreTruncated() {
        string path = ProjectNativeTests.Fixture("actuals.mpp");
        var sourceBytes = File.ReadAllBytes(path);
        using var native = ProjectDocument.Load(path, new ProjectLoadOptions { MaxDiagnostics = 1 });

        var result = native.CalculateSchedule(new ProjectScheduleOptions { RejectUnsupportedNativeTiming = true });

        Assert.Contains(result.Report.Diagnostics, item => item.Code == "PROJECT_NATIVE_WORK_CURVE_PROFILE"
            && item.Severity == OfficeDiagnosticSeverity.Error && item.Location == "/Assignment[UID=2]/TimephasedData");
        Assert.Empty(result.Tasks);
        Assert.Throws<InvalidDataException>(() => native.ApplySchedule(result));
        Assert.False(native.IsModified);
        using var output = new MemoryStream();
        native.Save(output);
        Assert.Equal(sourceBytes, output.ToArray());
    }

    [Fact]
    public void SummarySizedNonFlatContourRejectsStrictDatesWithoutChangingDefaultProjection() {
        var bytes = File.ReadAllBytes(ProjectNativeTests.Fixture("delivery.mpp"));
        Assert.True(OfficeCompoundFileReader.TryRead(bytes, out OfficeCompoundFile? compound, out var error), error);
        const string prefix = "   114/TBkndAssn/";
        var metadata = compound!.Streams[prefix + "VarMeta"];
        var workData = (byte[])compound.Streams[prefix + "Var2Data"].Clone();
        // Keep the producer record size and segment count. Only the stored contour changes.
        int entry = Enumerable.Range(0, (metadata.Length - 24) / 12).Select(i => 24 + i * 12)
            .Single(offset => BitConverter.ToInt32(metadata, offset) == 4 && BitConverter.ToUInt32(metadata, offset + 8) == 0x0f400031);
        int start = BitConverter.ToInt32(metadata, entry + 4);
        Assert.Equal(72, BitConverter.ToInt32(workData, start));
        Assert.Equal((ushort)0, BitConverter.ToUInt16(workData, start + 4));
        Assert.Equal((ushort)0, BitConverter.ToUInt16(workData, start + 4 + 28));
        workData[start + 4 + 28] = 2;
        var contouredBytes = OfficeCompoundFileWriter.Rewrite(compound, new Dictionary<string, byte[]> { [prefix + "Var2Data"] = workData });
        using var native = ProjectDocument.Load(new MemoryStream(contouredBytes));

        var projection = native.CalculateSchedule();
        var strict = native.CalculateSchedule(new ProjectScheduleOptions { RejectUnsupportedNativeTiming = true });

        projection.Report.ThrowIfErrors();
        Assert.NotEmpty(projection.Tasks);
        Assert.Contains(strict.Report.Diagnostics, item => item.Code == "PROJECT_NATIVE_WORK_CURVE_PROFILE"
            && item.Severity == OfficeDiagnosticSeverity.Error && item.Location == "/Assignment[UID=4]/TimephasedData");
        Assert.Empty(strict.Tasks);
    }

    [Fact]
    public void IgnoringTheResourceCalendarRejectsStrictDatesWithoutChangingDefaultProjection() {
        var bytes = File.ReadAllBytes(ProjectNativeTests.Fixture("calendars.mpp"));
        Assert.True(OfficeCompoundFileReader.TryRead(bytes, out OfficeCompoundFile? compound, out var error), error);
        const string prefix = "   114/TBkndTask/";
        var metadata = (byte[])compound!.Streams[prefix + "FixedMeta"].Clone();
        var fixedData = compound.Streams[prefix + "FixedData"];

        // Project 2024 stores task 3's IgnoreResourceCalendar flag in the primary metadata row.
        int recordCount = BitConverter.ToInt32(metadata, 8);
        int rowWidth = (metadata.Length - 16) / recordCount;
        int row = Enumerable.Range(0, recordCount).Select(index => 16 + index * rowWidth)
            .Single(offset => (BitConverter.ToUInt16(metadata, offset) & 6) == 0 &&
                BitConverter.ToInt32(fixedData, BitConverter.ToInt32(metadata, offset + 4) + 4) == 3);
        Assert.Equal(0, metadata[row + 17] & 0x20);
        metadata[row + 17] |= 0x20;
        var changed = OfficeCompoundFileWriter.Rewrite(compound, new Dictionary<string, byte[]> { [prefix + "FixedMeta"] = metadata });
        using var native = ProjectDocument.Load(new MemoryStream(changed));

        var projection = native.CalculateSchedule();
        var strict = native.CalculateSchedule(new ProjectScheduleOptions { RejectUnsupportedNativeTiming = true });

        projection.Report.ThrowIfErrors();
        Assert.Contains(projection.Tasks, task => task.TaskUid == 3);
        Assert.True(native.Tasks.GetByUid(3).IgnoreResourceCalendar);
        Assert.Contains(projection.Report.Diagnostics, item => item.Code == "PROJECT_NATIVE_RESOURCE_CALENDAR_PROFILE"
            && item.Severity == OfficeDiagnosticSeverity.Warning && item.Location == "/Task[UID=3]/IgnoreResourceCalendar");
        Assert.Contains(strict.Report.Diagnostics, item => item.Code == "PROJECT_NATIVE_RESOURCE_CALENDAR_PROFILE"
            && item.Severity == OfficeDiagnosticSeverity.Error && item.Location == "/Task[UID=3]/IgnoreResourceCalendar");
        Assert.Empty(strict.Tasks);
    }

    [Fact]
    public void RewrittenNativeOutputRequiresInspectionBeforeStrictDateCalculation() {
        using var native = ProjectDocument.Load(ProjectNativeTests.Fixture("delivery.mpp"));
        string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".mpp");
        var options = new ProjectScheduleOptions { RejectUnsupportedNativeTiming = true };

        try {
            native.Save(path);
            native.CalculateSchedule(options).Report.ThrowIfErrors();
            native.Name = "Edited name";
            native.Save(path);

            var strict = native.CalculateSchedule(options);
            Assert.Contains(strict.Report.Diagnostics, item => item.Code == "PROJECT_NATIVE_SCHEDULE_PROFILE");
            Assert.Empty(strict.Tasks);
            using var reopened = ProjectDocument.Load(path);
            var reopenedResult = reopened.CalculateSchedule(options);
            reopenedResult.Report.ThrowIfErrors();
            Assert.NotEmpty(reopenedResult.Tasks);
        } finally {
            if (File.Exists(path)) File.Delete(path);
        }
    }

    [Fact]
    public void OlderNativeInputStillSupportsTheDefaultProjectionAndRejectsStrictDates() {
        using var native = ProjectDocument.Load(ProjectNativeTests.Fixture("delivery.mpp", "Project2024Mpp12"));

        var projection = native.CalculateSchedule();
        var strict = native.CalculateSchedule(new ProjectScheduleOptions { RejectUnsupportedNativeTiming = true });

        projection.Report.ThrowIfErrors();
        Assert.NotEmpty(projection.Tasks);
        Assert.Contains(projection.Report.Diagnostics, item => item.Code == "PROJECT_NATIVE_SCHEDULE_PROJECTION");
        Assert.Contains(strict.Report.Diagnostics, item => item.Code == "PROJECT_NATIVE_SCHEDULE_PROFILE" && item.Severity == OfficeDiagnosticSeverity.Error);
        Assert.Empty(strict.Tasks);
    }
}
