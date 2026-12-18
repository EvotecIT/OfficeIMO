namespace OfficeIMO.Project.Tests;

public sealed class ProjectCalendarRotationTests {
    [Theory]
    [InlineData(ProjectFileFormat.Mpp12)]
    [InlineData(ProjectFileFormat.Mpp14)]
    public void FullNativeDateRangeDoesNotTurnAWeeklyClosureIntoAShift(ProjectFileFormat format) {
        using var project = ProjectDocument.Create();
        project.Calendar = project.Calendars.AddStandardWorkingWeek();
        var closure = project.Calendar.Exceptions.Add();
        var start = new DateTime(1983, 12, 31);
        project.Settings.StartDate = new DateTime(2026, 10, 5, 8, 0, 0);
        closure.FromDate = start;
        closure.ToDate = start.AddDays(65536).AddMinutes(-1);
        closure.Name = "Closure";
        closure.IsWorking = false;
        closure.SetRecurrence(new ProjectRecurrenceRule {
            Start = start, Count = 65536, Interval = 1, Frequency = ProjectRecurrenceFrequency.Weekly,
            DaysOfWeek = new[] { DayOfWeek.Sunday, DayOfWeek.Monday, DayOfWeek.Tuesday, DayOfWeek.Wednesday,
                DayOfWeek.Thursday, DayOfWeek.Friday, DayOfWeek.Saturday }
        });
        using var output = new MemoryStream();
        project.Save(output, new ProjectSaveOptions { Format = format });
        output.Position = 0;
        using var loaded = ProjectDocument.Load(output);
        var actual = Assert.Single(loaded.Calendar!.Exceptions);
        Assert.False(actual.IsWorking);
        Assert.Empty(actual.WorkingTimes);
        Assert.Equal(65536, actual.GetRecurrence()!.Count);
    }

    [Theory]
    [InlineData("MonthItem")]
    [InlineData("DaysOfWeek")]
    public void WeeklyEditCannotEraseAnUndecodedSelector(string selector) {
        var xml = System.Xml.Linq.XDocument.Load(ProjectNativeTests.Fixture("Rotation.xml", "Project2024Rotation"));
        var ns = xml.Root!.Name.Namespace;
        var calendar = xml.Descendants(ns + "Calendar").Single(c => (string?)c.Element(ns + "Name") == "Rotation 6");
        calendar.Descendants(ns + "Exception").Single().Add(new System.Xml.Linq.XElement(ns + selector, 3));
        if (selector == "DaysOfWeek") {
            Assert.Throws<InvalidDataException>(() => ProjectDocument.Parse(xml.ToString()));
            return;
        }
        using var document = ProjectDocument.Parse(xml.ToString());
        var exception = Assert.Single(document.Calendars.Single(c => c.Name == "Rotation 6").Exceptions);
        var replacement = exception.GetRecurrence()!;
        replacement.Count = 2;
        Assert.Throws<NotSupportedException>(() => exception.SetRecurrence(replacement));
        var restored = System.Xml.Linq.XDocument.Parse(document.ToXml()).Descendants(ns + "Calendar")
            .Single(c => (string?)c.Element(ns + "Name") == "Rotation 6");
        Assert.Equal(calendar.Descendants(ns + selector).Select(e => e.Value), restored.Descendants(ns + selector).Select(e => e.Value));
    }

    [Fact]
    public void ShortenedSeriesPreservesAnnotatedOccurrenceAndRejectsRemovingOrMovingIt() {
        var xml = System.Xml.Linq.XDocument.Load(ProjectNativeTests.Fixture("Rotation.xml", "Project2024Rotation"));
        var ns = xml.Root!.Name.Namespace;
        var calendar = xml.Descendants(ns + "Calendar").Single(c => (string?)c.Element(ns + "Name") == "Rotation 6");
        var second = calendar.Descendants(ns + "WeekDay").Where(d => (int?)d.Element(ns + "DayType") == 0).ElementAt(1);
        System.Xml.Linq.XNamespace vendor = "urn:officeimo:calendar";
        second.SetAttributeValue(vendor + "location", "Plant B");
        second.Add(new System.Xml.Linq.XElement(vendor + "reason", "Maintenance"));
        using var document = ProjectDocument.Parse(xml.ToString());
        var exception = Assert.Single(document.Calendars.Single(c => c.Name == "Rotation 6").Exceptions);
        var replacement = exception.GetRecurrence()!;
        replacement.Count = 2;
        exception.SetRecurrence(replacement);
        long revision = document.Revision;
        replacement.Count = 1;
        Assert.Throws<NotSupportedException>(() => exception.SetRecurrence(replacement));
        replacement.Count = 2;
        replacement.Start = replacement.Start.AddDays(7);
        Assert.Throws<NotSupportedException>(() => exception.SetRecurrence(replacement));
        Assert.Equal(revision, document.Revision);

        string saved = document.ToXml();
        var output = System.Xml.Linq.XDocument.Parse(saved);
        var row = Assert.Single(output.Descendants(vendor + "reason")).Parent!;
        Assert.Equal("Maintenance", (string?)row.Element(vendor + "reason"));
        Assert.Equal("Plant B", (string?)row.Attribute(vendor + "location"));
        Assert.Equal("2026-10-19T00:00:00", (string?)row.Element(ns + "TimePeriod")!.Element(ns + "FromDate"));
        using var reopened = ProjectDocument.Parse(saved);
        var rotation = reopened.Calendars.Single(c => c.Name == "Rotation 6");
        Assert.Equal(2, Assert.Single(rotation.Exceptions).GetRecurrence()!.Count);
        Assert.DoesNotContain(rotation.WeekDays, day => day.Day == null);
    }

    [Theory]
    [InlineData(0)]
    [InlineData(1)]
    public void IncompleteLegacyMirrorsBlockReplacementWithoutChangingTheRule(int missingIndex) {
        var xml = System.Xml.Linq.XDocument.Load(ProjectNativeTests.Fixture("Rotation.xml", "Project2024Rotation"));
        var ns = xml.Root!.Name.Namespace;
        var calendar = xml.Descendants(ns + "Calendar").Single(c => (string?)c.Element(ns + "Name") == "Rotation 6");
        calendar.Descendants(ns + "WeekDay").Where(d => (int?)d.Element(ns + "DayType") == 0).ElementAt(missingIndex).Remove();
        using var document = ProjectDocument.Parse(xml.ToString());
        var exception = Assert.Single(document.Calendars.Single(c => c.Name == "Rotation 6").Exceptions);
        var replacement = exception.GetRecurrence()!;
        replacement.Start = replacement.Start.AddDays(1);
        replacement.DaysOfWeek = new[] { DayOfWeek.Tuesday }.Concat(replacement.DaysOfWeek.Skip(1)).ToArray();
        var revision = document.Revision;
        Assert.Throws<NotSupportedException>(() => exception.SetRecurrence(replacement));
        Assert.Equal(revision, document.Revision);
        Assert.Equal(DayOfWeek.Monday, Assert.Single(exception.GetRecurrence()!.DaysOfWeek));
    }

    [Theory]
    [InlineData("Ends.mpp")]
    [InlineData("Ends12.mpp")]
    [InlineData("Ends.xml")]
    [InlineData("Ends12.xml")]
    public void ShortMonthsUseTheLastDayOnlyForRulesThatRequestIt(string file) {
        using var project = ProjectDocument.Load(ProjectNativeTests.Fixture(file, "Project2024Rotation"));
        var monthly = project.Calendars.Single(c => c.Name == "Rotation 4");
        var yearly = project.Calendars.Single(c => c.Name == "Rotation 2");
        var start = new DateTime(2026, 10, 5, 8, 0, 0);
        Assert.Equal(new DateTime(2029, 1, 23, 17, 0, 0), monthly.AddWorkingMinutes(start, 600 * 480));
        Assert.Equal(new DateTime(2029, 1, 22, 17, 0, 0), yearly.AddWorkingMinutes(start, 600 * 480));
        var month = Assert.Single(monthly.Exceptions).GetRecurrence()!;
        Assert.Equal(new DateTime(2026, 11, 30), month.Expand()[1]);
        var leap = Assert.Single(yearly.Exceptions).GetRecurrence()!;
        Assert.Equal(new DateTime(2027, 2, 28), leap.Expand()[0]);
        Assert.Equal(new DateTime(2028, 2, 29), leap.Expand()[1]);
        Assert.Equal(new DateTime(2029, 2, 28), leap.Expand()[2]);
        var ordinary = new ProjectRecurrenceRule {
            Start = month.Start, DayOfMonth = 31, Frequency = ProjectRecurrenceFrequency.Monthly, Count = 2
        };
        Assert.Equal(new DateTime(2026, 12, 31), ordinary.Expand()[1]);
        Assert.Throws<ArgumentException>(() => monthly.Exceptions[0].SetRecurrence(ordinary));
    }

    [Fact]
    public void ReplacingAnXmlRotationReleasesOldDatesAndPreservesNeighboringCalendars() {
        using var project = ProjectDocument.Load(ProjectNativeTests.Fixture("Months.xml", "Project2024Rotation"));
        var calendar = project.Calendars.Single(c => c.Name == "Rotation 5");
        var exception = Assert.Single(calendar.Exceptions);
        var rule = exception.GetRecurrence()!;
        rule.WeekOrdinal = -1;
        rule.Count = 4;
        exception.SetRecurrence(rule);
        using var reopened = project.Clone();
        var changed = reopened.Calendars.Single(c => c.Name == "Rotation 5");
        Assert.Equal(480m, changed.WorkingMinutesBetween(new DateTime(2026, 10, 5), new DateTime(2026, 10, 6)));
        Assert.Empty(changed.GetWorkingIntervals(new DateTime(2026, 10, 26)));
        Assert.Equal(4, Assert.Single(changed.Exceptions).GetRecurrence()!.Count);
        Assert.Empty(reopened.Calendars.Single(c => c.Name == "Rotation 4").GetWorkingIntervals(new DateTime(2026, 10, 5)));
    }

    [Theory]
    [InlineData("Months.mpp")]
    [InlineData("Months12.mpp")]
    [InlineData("Months.xml")]
    [InlineData("Months12.xml")]
    public void MonthlyAndYearlyExceptionsFollowProjectThroughTheFirstYear(string file) {
        using var project = ProjectDocument.Load(ProjectNativeTests.Fixture(file, "Project2024Rotation"));
        foreach (var (type, finish) in new[] { (4, 16), (2, 12), (5, 17), (3, 15) }) {
            var calendar = project.Calendars.Single(c => c.Name == "Rotation " + type);
            Assert.DoesNotContain(calendar.WeekDays, d => d.Day == null);
            var expected = new DateTime(2027, 11, finish, 17, 0, 0);
            Assert.Equal(expected, calendar.AddWorkingMinutes(new DateTime(2026, 10, 5, 8, 0, 0), 290 * 480));
            var exception = Assert.Single(calendar.Exceptions);
            var rule = exception.GetRecurrence()!;
            var dates = rule.Expand();
            Assert.Equal(3, dates.Count);
            Assert.Equal(exception.ToDate!.Value.Date, dates.Last());
            foreach (var date in dates) Assert.Empty(calendar.GetWorkingIntervals(date));
            rule.Count++;
            Assert.Equal(3, exception.GetRecurrence()!.Count);
        }
    }

    [Fact]
    public void MonthlyAndYearlyRuleEditsReachNativeAndXmlWithoutChangingTheInputRule() {
        using var project = ProjectDocument.Load(ProjectNativeTests.Fixture("Months.mpp", "Project2024Rotation"));
        foreach (var calendar in project.Calendars.Where(c => c.Name?.StartsWith("Rotation ", StringComparison.Ordinal) == true)) {
            var exception = Assert.Single(calendar.Exceptions);
            var rule = exception.GetRecurrence()!;
            rule.Count = 4;
            exception.SetRecurrence(rule);
            rule.Count = 2;
            Assert.Equal(4, exception.GetRecurrence()!.Count);
        }
        var options = new ProjectSaveOptions { LossPolicy = OfficeLossPolicy.Report };
        using var native = project.Clone(options);
        using var xml = ProjectDocument.Parse(project.ToXml(options));
        foreach (var document in new[] { native, xml }) {
            foreach (var (type, finish) in new[] { (4, "2027-04-05"), (2, "2030-09-05"), (5, "2027-04-05"), (3, "2030-09-02") }) {
                var calendar = document.Calendars.Single(c => c.Name == "Rotation " + type);
                var rule = Assert.Single(calendar.Exceptions).GetRecurrence()!;
                Assert.Equal(4, rule.Count);
                Assert.Equal(finish, rule.Expand().Last().ToString("yyyy-MM-dd", System.Globalization.CultureInfo.InvariantCulture));
            }
        }
    }

    [Theory]
    [InlineData("Rotation.mpp")]
    [InlineData("Rotation12.mpp")]
    [InlineData("Rotation.xml")]
    [InlineData("Rotation12.xml")]
    public void AlternateMondayClosureKeepsTheInterveningMondayAvailable(string file) {
        var path = ProjectNativeTests.Fixture(file, "Project2024Rotation");
        using var document = ProjectDocument.Load(path);
        var calendar = document.Calendars.Single(item => item.Name == "Rotation 6");
        var closure = Assert.Single(calendar.Exceptions);
        Assert.Equal(2, closure.GetRecurrence()!.Interval);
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
        using var converted = ProjectDocument.Parse(document.ToXml(new ProjectSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
        var restored = converted.Calendars.Single(item => item.Name == "Rotation 6");
        Assert.Empty(restored.GetWorkingIntervals(first.AddDays(44)));
        Assert.Equal(480m, restored.WorkingMinutesBetween(first.AddDays(65), first.AddDays(66)));
    }

    [Theory]
    [InlineData("Shift12.mpp", "Rotation 6", 22)]
    [InlineData("Shift12.xml", "Rotation 6", 22)]
    [InlineData("Shift.mpp", "Rotation 6", 22)]
    [InlineData("Shift.xml", "Rotation 6", 22)]
    [InlineData("Daily.mpp", "Rotation 1", 26)]
    public void ShortWorkingExceptionsSurvivePatternRewrite(string file, string name, int finishDay) {
        using var document = ProjectDocument.Load(ProjectNativeTests.Fixture(file, "Project2024Rotation"));
        var calendar = document.Calendars.Single(item => item.Name == name);
        var first = new DateTime(2026, 10, 5);
        var rule = Assert.Single(calendar.Exceptions);
        Assert.True(rule.IsWorking);
        if (finishDay == 22) Assert.Equal(new[] { DayOfWeek.Monday, DayOfWeek.Wednesday }, rule.GetRecurrence()!.DaysOfWeek);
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
    [InlineData(ProjectFileFormat.Mpp12)]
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
        rule.SetRecurrence(new ProjectRecurrenceRule {
            Start = new DateTime(2026, 10, 5), Count = 6, Frequency = ProjectRecurrenceFrequency.Weekly,
            Interval = 3, DaysOfWeek = new[] { DayOfWeek.Monday, DayOfWeek.Wednesday }
        });
        Assert.Throws<ArgumentException>(() => rule.SetRecurrence(new ProjectRecurrenceRule { Count = 0 }));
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
        Assert.Equal(3, Assert.Single(reopened.Calendar.Exceptions).GetRecurrence()!.Interval);
        if (format == ProjectFileFormat.Xml) {
            reopened.Tasks.Add("Follow-up");
            using var edited = reopened.Clone();
            Assert.Contains(edited.AllTasks, t => t.Name == "Follow-up");
            Assert.Equal(3, Assert.Single(edited.Calendar!.Exceptions).GetRecurrence()!.Interval);
        }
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
        using var xml = ProjectDocument.Parse(native.ToXml(new ProjectSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
        var calendar = xml.Calendars.Single(item => item.Name == "Rotation 6");
        Assert.Equal(2, Assert.Single(calendar.Exceptions).GetRecurrence()!.Interval);
        Assert.Empty(calendar.GetWorkingIntervals(new DateTime(2026, 10, 19)));
        Assert.Equal(480m, calendar.WorkingMinutesBetween(new DateTime(2026, 10, 12), new DateTime(2026, 10, 13)));
    }

    [Theory]
    [InlineData("Boundary.xml")]
    [InlineData("Boundary12.xml")]
    [InlineData("Boundary.mpp")]
    [InlineData("Boundary12.mpp")]
    public void WeeklyExceptionsRespectPartialSundayWeeksAndAdjacentMirrors(string file) {
        using var document = ProjectDocument.Load(ProjectNativeTests.Fixture(file, "Project2024Rotation"));
        var start = new DateTime(2026, 10, 5, 8, 0, 0);
        for (int i = 0; i < 6; i++) {
            var calendar = document.Calendars.Single(item => item.Name == "Boundary " + i);
            var exception = Assert.Single(calendar.Exceptions);
            var rule = Assert.IsType<ProjectRecurrenceRule>(exception.GetRecurrence());
            Assert.DoesNotContain(calendar.WeekDays, day => day.Day == null);
            Assert.Equal(exception.ToDate!.Value.Date, rule.Expand().Last());
            foreach (var date in rule.Expand())
                Assert.Equal(120m, calendar.WorkingMinutesBetween(date, date.AddDays(1)));
            Assert.Equal(document.Tasks.Single(t => t.Name == calendar.Name).Finish, calendar.AddWorkingMinutes(start, 28 * 480));
            if (i == 0) {
                rule.Count = 8;
                exception.SetRecurrence(rule);
            }
        }
        using var saved = new MemoryStream();
        document.Save(saved, new ProjectSaveOptions { LossPolicy = file.EndsWith(".mpp", StringComparison.Ordinal) ? OfficeLossPolicy.Report : OfficeLossPolicy.Fail });
        saved.Position = 0;
        using var restored = ProjectDocument.Load(saved);
        var changed = restored.Calendars.Single(c => c.Name == "Boundary 0");
        Assert.Equal(8, Assert.Single(changed.Exceptions).GetRecurrence()!.Count);
        Assert.Equal(120m, changed.WorkingMinutesBetween(new DateTime(2026, 11, 15), new DateTime(2026, 11, 16)));
    }
}
