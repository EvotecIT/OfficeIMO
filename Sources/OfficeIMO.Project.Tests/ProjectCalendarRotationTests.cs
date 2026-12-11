namespace OfficeIMO.Project.Tests;

public sealed class ProjectCalendarRotationTests {
    [Theory]
    [InlineData("mpp")]
    [InlineData("xml")]
    public void AlternateMondayClosureKeepsTheInterveningMondayAvailable(string extension) {
        var path = ProjectNativeTests.Fixture("Rotation." + extension, "Project2024Rotation");
        using var document = ProjectDocument.Load(path);
        var calendar = document.Calendars.Single(item => item.Name == "Rotation 6");
        var closure = Assert.Single(calendar.Exceptions);
        Assert.Equal(2, closure.RepeatEveryWeeks);
        Assert.DoesNotContain(calendar.WeekDays, day => day.Day == null);
        var first = new DateTime(2026, 10, 5);
        Assert.Empty(calendar.GetWorkingIntervals(first));
        Assert.Equal(480m, calendar.WorkingMinutesBetween(first.AddDays(7), first.AddDays(8)));
        Assert.Empty(calendar.GetWorkingIntervals(first.AddDays(14)));
        Assert.Empty(calendar.GetWorkingIntervals(first.AddDays(28)));
        Assert.Equal(480m, calendar.WorkingMinutesBetween(first.AddDays(42), first.AddDays(43)));
        Assert.Equal(new DateTime(2026, 10, 22, 17, 0, 0), calendar.AddWorkingMinutes(first.AddHours(8), 12 * 480));
        using var saved = new MemoryStream();
        document.Save(saved);
        Assert.Equal(File.ReadAllBytes(path), saved.ToArray());
        var mpx = document.AssessSave(new ProjectSaveOptions { Format = ProjectFileFormat.Mpx4 });
        Assert.Contains(mpx.Diagnostics, d => d.Code == "PROJECT_MPX_CALENDAR_RECURRENCE" && d.Severity == OfficeDiagnosticSeverity.Error);
        closure.ToDate = first.AddDays(10);
        Assert.Contains(document.Validate().Diagnostics, d => d.Code == "PROJECT_CALENDAR_ROTATION_EDIT");
    }

    [Fact]
    public void NativeWeeklyClosureKeepsItsIntervalInXmlWithoutLegacyDayRows() {
        using var native = ProjectDocument.Load(ProjectNativeTests.Fixture("Rotation.mpp", "Project2024Rotation"));
        using var xml = ProjectDocument.Parse(native.ToXml(new ProjectSaveOptions { AllowLoss = true }));
        var calendar = xml.Calendars.Single(item => item.Name == "Rotation 6");
        Assert.Equal(2, Assert.Single(calendar.Exceptions).RepeatEveryWeeks);
        Assert.Empty(calendar.GetWorkingIntervals(new DateTime(2026, 10, 19)));
        Assert.Equal(480m, calendar.WorkingMinutesBetween(new DateTime(2026, 10, 12), new DateTime(2026, 10, 13)));
    }
}
