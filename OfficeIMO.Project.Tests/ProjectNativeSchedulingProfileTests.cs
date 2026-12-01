using OfficeIMO.Core.Internal;

namespace OfficeIMO.Project.Tests;

public sealed class ProjectNativeSchedulingProfileTests {
    [Fact]
    public void StrictDateCalculationMatchesFlatProducerDatesWithoutChangingSourceBytes() {
        string path = ProjectNativeTests.Fixture("delivery.mpp");
        var sourceBytes = File.ReadAllBytes(path);
        using var native = ProjectDocument.Load(path);
        using var producerXml = ProjectDocument.Load(ProjectNativeTests.Fixture("delivery.xml"));

        var result = native.CalculateSchedule(new ProjectScheduleOptions { RequireQualifiedNativeInput = true });

        result.Report.ThrowIfErrors();
        var scheduled = Assert.Single(result.Tasks, task => task.TaskUid == 3);
        var expected = producerXml.Tasks.GetByUid(scheduled.TaskUid);
        Assert.Equal(expected.Start, scheduled.Start);
        Assert.Equal(expected.Finish, scheduled.Finish);
        Assert.DoesNotContain(result.Report.NativeDiagnostics, item => item.Code == "PROJECT_NATIVE_SCHEDULE_PROJECTION");
        var assignments = native.CalculateSchedule(new ProjectScheduleOptions { CalculateAssignments = true, RequireQualifiedNativeInput = true });
        Assert.Contains(assignments.Report.NativeDiagnostics, item => item.Code == "PROJECT_NATIVE_ASSIGNMENT_PROFILE" && item.Severity == ProjectDiagnosticSeverity.Error);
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

        var result = native.CalculateSchedule(new ProjectScheduleOptions { RequireQualifiedNativeInput = true });

        Assert.Contains(result.Report.NativeDiagnostics, item => item.Code == "PROJECT_NATIVE_WORK_CURVE_PROFILE"
            && item.Severity == ProjectDiagnosticSeverity.Error && item.Location == "/Assignment[UID=2]/TimephasedData");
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
        var strict = native.CalculateSchedule(new ProjectScheduleOptions { RequireQualifiedNativeInput = true });

        projection.Report.ThrowIfErrors();
        Assert.NotEmpty(projection.Tasks);
        Assert.Contains(strict.Report.NativeDiagnostics, item => item.Code == "PROJECT_NATIVE_WORK_CURVE_PROFILE"
            && item.Severity == ProjectDiagnosticSeverity.Error && item.Location == "/Assignment[UID=4]/TimephasedData");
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
        var strict = native.CalculateSchedule(new ProjectScheduleOptions { RequireQualifiedNativeInput = true });

        projection.Report.ThrowIfErrors();
        Assert.Contains(projection.Tasks, task => task.TaskUid == 3);
        Assert.Contains(strict.Report.NativeDiagnostics, item => item.Code == "PROJECT_NATIVE_RESOURCE_CALENDAR_PROFILE"
            && item.Severity == ProjectDiagnosticSeverity.Error && item.Location == "/Task[UID=3]/IgnoreResourceCalendar");
        Assert.Empty(strict.Tasks);
    }

    [Fact]
    public void RewrittenNativeOutputRequiresInspectionBeforeStrictDateCalculation() {
        using var native = ProjectDocument.Load(ProjectNativeTests.Fixture("delivery.mpp"));
        string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".mpp");
        var options = new ProjectScheduleOptions { RequireQualifiedNativeInput = true };

        try {
            native.Save(path);
            native.CalculateSchedule(options).Report.ThrowIfErrors();
            native.Name = "Edited name";
            native.Save(path);

            var strict = native.CalculateSchedule(options);
            Assert.Contains(strict.Report.NativeDiagnostics, item => item.Code == "PROJECT_NATIVE_SCHEDULE_PROFILE");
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
        var strict = native.CalculateSchedule(new ProjectScheduleOptions { RequireQualifiedNativeInput = true });

        projection.Report.ThrowIfErrors();
        Assert.NotEmpty(projection.Tasks);
        Assert.Contains(projection.Report.NativeDiagnostics, item => item.Code == "PROJECT_NATIVE_SCHEDULE_PROJECTION");
        Assert.Contains(strict.Report.NativeDiagnostics, item => item.Code == "PROJECT_NATIVE_SCHEDULE_PROFILE" && item.Severity == ProjectDiagnosticSeverity.Error);
        Assert.Empty(strict.Tasks);
    }
}
