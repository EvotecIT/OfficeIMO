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

    [Theory]
    [InlineData("mpp")]
    [InlineData("xml")]
    public void EveryThirdMondayAndWednesdaySkipsTwoInterveningWeeks(string extension) {
        using var document = ProjectDocument.Load(ProjectNativeTests.Fixture("Multi." + extension, "Project2024Rotation"));
        var calendar = document.Calendars.Single(item => item.Name == "Rotation 6");
        var first = new DateTime(2026, 10, 5);
        Assert.DoesNotContain(calendar.WeekDays, day => day.Day == null);
        Assert.Empty(calendar.GetWorkingIntervals(first.AddDays(2)));
        Assert.Equal(480m, calendar.WorkingMinutesBetween(first.AddDays(9), first.AddDays(10)));
        Assert.Empty(calendar.GetWorkingIntervals(first.AddDays(21)));
        Assert.Equal(new DateTime(2026, 10, 22, 17, 0, 0), calendar.AddWorkingMinutes(first.AddHours(8), 12 * 480));
        using var converted = ProjectDocument.Parse(document.ToXml(new ProjectSaveOptions { AllowLoss = true }));
        var restored = converted.Calendars.Single(item => item.Name == "Rotation 6");
        Assert.Empty(restored.GetWorkingIntervals(first.AddDays(44)));
        Assert.Equal(480m, restored.WorkingMinutesBetween(first.AddDays(65), first.AddDays(66)));
    }

    [Theory]
    [InlineData("Shift.mpp", "Rotation 6", 22)]
    [InlineData("Shift.xml", "Rotation 6", 22)]
    [InlineData("Daily.mpp", "Rotation 1", 26)]
    public void ShortWorkingExceptionsSurvivePatternRewrite(string file, string name, int finishDay) {
        using var document = ProjectDocument.Load(ProjectNativeTests.Fixture(file, "Project2024Rotation"));
        var calendar = document.Calendars.Single(item => item.Name == name);
        var first = new DateTime(2026, 10, 5);
        var rule = Assert.Single(calendar.Exceptions);
        Assert.True(rule.IsWorking);
        if (finishDay == 22) Assert.Equal(new[] { DayOfWeek.Monday, DayOfWeek.Wednesday }, rule.RepeatOn);
        Assert.Equal(120m, calendar.WorkingMinutesBetween(first, first.AddDays(1)));
        Assert.Equal(new DateTime(2026, 10, finishDay, 12, 0, 0), calendar.AddWorkingMinutes(first.AddHours(8), 12 * 480));
        rule.Name = "Reduced shift";
        using var saved = new MemoryStream();
        document.Save(saved);
        saved.Position = 0;
        using var restored = ProjectDocument.Load(saved);
        var reopened = restored.Calendars.Single(item => item.Name == name);
        Assert.Equal("Reduced shift", Assert.Single(reopened.Exceptions).Name);
        Assert.Equal(120m, reopened.WorkingMinutesBetween(first, first.AddDays(1)));
        Assert.Equal(new DateTime(2026, 10, finishDay, 12, 0, 0), reopened.AddWorkingMinutes(first.AddHours(8), 12 * 480));
    }

    [Theory]
    [InlineData(ProjectFileFormat.Mpp14)]
    [InlineData(ProjectFileFormat.Xml)]
    public void AuthoredWeeklyRuleSurvivesStrictSave(ProjectFileFormat format) {
        using var project = ProjectDocument.Create();
        project.Name = "Rotation";
        project.Settings.StartDate = new DateTime(2026, 10, 5, 8, 0, 0);
        project.Calendar = project.Calendars.AddStandardWorkingWeek();
        var rule = project.Calendar.Exceptions.Add();
        rule.Name = "Reduced shift";
        rule.FromDate = new DateTime(2026, 10, 5);
        rule.ToDate = new DateTime(2026, 11, 18, 23, 59, 0);
        rule.IsWorking = true;
        var shift = rule.WorkingTimes.Add();
        shift.From = TimeSpan.FromHours(10);
        shift.To = TimeSpan.FromHours(12);
        rule.SetWeeklyPattern(3, DayOfWeek.Monday, DayOfWeek.Wednesday);
        Assert.Throws<InvalidOperationException>(() => rule.SetWeeklyPattern(2, DayOfWeek.Monday));
        var task = project.Tasks.Add("Rotation task");
        task.Duration = ProjectDuration.WorkingDays(12);
        project.Recalculate(new ProjectScheduleOptions { CalculateAssignments = true });
        var expected = new DateTime(2026, 10, 22, 12, 0, 0);
        Assert.Equal(expected, task.Finish);
        using var saved = new MemoryStream();
        project.Save(saved, new ProjectSaveOptions { Format = format });
        saved.Position = 0;
        using var reopened = ProjectDocument.Load(saved);
        Assert.Equal(expected, reopened.Calendar!.AddWorkingMinutes(project.Settings.StartDate.Value, 12 * 480));
        Assert.Equal(3, Assert.Single(reopened.Calendar.Exceptions).RepeatEveryWeeks);
    }

    [Fact]
    public void OverlapChecksConsiderOnlyActualOccurrences() {
        using var project = ProjectDocument.Load(ProjectNativeTests.Fixture("Multi.mpp", "Project2024Rotation"));
        var calendar = project.Calendars.Single(item => item.Name == "Rotation 6");
        var extra = calendar.Exceptions.Add();
        extra.Name = "Closure";
        extra.IsWorking = false;
        extra.FromDate = new DateTime(2026, 10, 12);
        extra.ToDate = new DateTime(2026, 10, 12, 23, 59, 0);
        Assert.DoesNotContain(project.Validate().Diagnostics, d => d.Code == "PROJECT_CALENDAR_OVERLAP");
        extra.ToDate = new DateTime(2026, 10, 26, 23, 59, 0);
        Assert.Contains(project.AssessSave().Diagnostics, d => d.Code == "PROJECT_CALENDAR_OVERLAP");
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
