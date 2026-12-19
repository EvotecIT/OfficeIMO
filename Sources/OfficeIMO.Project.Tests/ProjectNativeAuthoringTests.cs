namespace OfficeIMO.Project.Tests;

public sealed class ProjectNativeAuthoringTests {
    [Fact]
    public void ImportedMpxAssignmentKeepsMissingRemainingWork() {
        using var mpx = new MemoryStream();
        using (var source = ProjectDocument.Create()) {
            source.Settings.StartDate = new DateTime(2026, 10, 5, 8, 0, 0);
            source.Calendar = source.Calendars.AddStandardWorkingWeek();
            var task = source.Tasks.Add("Design");
            task.Duration = ProjectDuration.WorkingDays(1);
            task.Start = source.Settings.StartDate;
            task.Finish = new DateTime(2026, 10, 5, 17, 0, 0);
            var assignment = source.Assignments.Add(task, source.Resources.AddWork("Engineer"), ProjectUnits.Percent(100));
            assignment.Work = ProjectWork.Hours(8);
            assignment.Start = task.Start;
            assignment.Finish = task.Finish;
            source.Save(mpx, new ProjectSaveOptions { Format = ProjectFileFormat.Mpx4, LossPolicy = OfficeLossPolicy.Report });
        }
        mpx.Position = 0;
        using var imported = ProjectDocument.Load(mpx);
        Assert.Equal(ProjectWork.Hours(8), Assert.Single(imported.Assignments).Work);
        using var mpp = new MemoryStream();

        imported.Save(mpp, new ProjectSaveOptions { Format = ProjectFileFormat.Mpp14, LossPolicy = OfficeLossPolicy.Report });

        mpp.Position = 0;
        using var reopened = ProjectDocument.Load(mpp);
        Assert.NotEqual(ProjectWork.Hours(8), Assert.Single(reopened.Assignments).RemainingWork);
    }

    [Theory]
    [InlineData(ProjectFileFormat.Mpp8)]
    [InlineData(ProjectFileFormat.Mpp9)]
    public void LaterSavesFollowTheDerivedRemainingWork(ProjectFileFormat format) {
        using var project = Create();
        var assignment = project.Assignments.Single();
        ProjectWork? Derived() => format == ProjectFileFormat.Mpp8 ? null : assignment.Work;
        assignment.RemainingWork = null;
        Assert.Equal(Derived(), RemainingAfterSave());
        assignment.RemainingWork = ProjectWork.Hours(1);
        Assert.Equal(ProjectWork.Hours(1), RemainingAfterSave());
        assignment.RemainingWork = null;
        Assert.Equal(Derived(), RemainingAfterSave());
        assignment.Work = ProjectWork.Hours(4);
        Assert.Equal(Derived(), RemainingAfterSave());
        assignment.Work = null;
        Assert.Null(RemainingAfterSave());

        ProjectWork? RemainingAfterSave() {
            string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".mpp");
            try {
                project.Save(path, new ProjectSaveOptions { Format = format, LossPolicy = OfficeLossPolicy.Report });
                using var reopened = ProjectDocument.Load(path);
                return Assert.Single(reopened.Assignments).RemainingWork;
            } finally {
                File.Delete(path);
            }
        }
    }

    [Theory]
    [InlineData(0, false)]
    [InlineData(0, true)]
    [InlineData(2, false)]
    public void DocumentedNativeAssignmentDefaultsOnlyOmittedRemainingWork(int actualHours, bool explicitRemainingWork) {
        string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".mpp");
        try {
            using var project = ProjectDocument.Create();
            project.Name = "Delivery";
            project.Settings.StartDate = new DateTime(2026, 10, 5, 8, 0, 0);
            project.Calendar = project.Calendars.AddStandardWorkingWeek();
            var engineer = project.Resources.AddWork("Engineer");
            engineer.DisplayId = 1;
            engineer.IsNull = false;
            engineer.Calendar = project.Calendars.Add("Engineer", project.Calendar);
            var task = project.Tasks.Add("Design");
            task.DisplayId = 1;
            task.IsManual = false;
            task.IsActive = true;
            task.IsNull = false;
            task.IsMilestone = false;
            task.IsCritical = false;
            task.EffortDriven = false;
            task.Duration = ProjectDuration.WorkingDays(1);
            task.Start = project.Settings.StartDate;
            task.Finish = new DateTime(2026, 10, 5, 17, 0, 0);
            var assignment = project.Assignments.Add(task, engineer, ProjectUnits.Percent(100));
            assignment.Work = ProjectWork.Hours(8);
            assignment.Start = task.Start;
            assignment.Finish = task.Finish;
            if (actualHours > 0) {
                var start = task.Start!.Value;
                var stop = start.AddHours(actualHours);
                task.ActualStart = assignment.ActualStart = start;
                task.Stop = assignment.Stop = stop;
                task.Resume = assignment.Resume = stop;
                task.PercentWorkComplete = assignment.PercentWorkComplete = 25;
                assignment.ActualWork = ProjectWork.Hours(actualHours);
                var actual = assignment.TimephasedData.Add();
                actual.Type = ProjectTimephasedType.AssignmentActualWork;
                actual.Uid = assignment.Uid;
                actual.Start = start;
                actual.Finish = stop;
                actual.Value = "PT2H";
                var remaining = assignment.TimephasedData.Add();
                remaining.Type = ProjectTimephasedType.AssignmentRemainingWork;
                remaining.Uid = assignment.Uid;
                remaining.Start = stop;
                remaining.Finish = task.Finish;
                remaining.Value = "PT6H";
            }
            if (explicitRemainingWork) {
                assignment.RemainingWork = ProjectWork.Hours(0);
                var failure = Assert.Throws<OfficeConversionException>(() => project.Save(path));
                Assert.Contains(failure.Report.Diagnostics, diagnostic => diagnostic.Code == "PROJECT_NATIVE_WORK_CURVE");
                Assert.False(File.Exists(path));
                return;
            }

            project.Save(path);

            Assert.Null(assignment.RemainingWork);
            using var reopened = ProjectDocument.Load(path);
            var saved = Assert.Single(reopened.Assignments);
            Assert.Equal(ProjectWork.Hours(8), saved.Work);
            Assert.Equal(assignment.ActualWork, saved.ActualWork);
            Assert.Equal(ProjectWork.Hours(8 - actualHours), saved.RemainingWork);
            Assert.Equal(task.Duration, saved.Task?.Duration);

            if (actualHours > 0) return;
            assignment.RemainingWork = ProjectWork.Hours(1);
            assignment.RemainingWork = null;
            Assert.Equal(ProjectWork.Hours(8), RemainingAfterSave());
            assignment.Work = ProjectWork.Hours(4);
            task.Finish = assignment.Finish = new DateTime(2026, 10, 5, 12, 0, 0);
            task.Duration = ProjectDuration.WorkingDays(0.5m);
            Assert.Equal(ProjectWork.Hours(4), RemainingAfterSave());

            ProjectWork? RemainingAfterSave() {
                project.Save(path, new ProjectSaveOptions { LossPolicy = OfficeLossPolicy.Report });
                using var again = ProjectDocument.Load(path);
                return Assert.Single(again.Assignments).RemainingWork;
            }
        } finally {
            File.Delete(path);
        }
    }

    [Fact]
    public void GeneratedRowsSkipReservedTaskAndResourceIds() {
        using var plan = ProjectDocument.Create();
        plan.Tasks.Add("Reserved").DisplayId = 2;
        plan.Resources.AddWork("Reserved").DisplayId = 2;
        var task = plan.Tasks.Add("Generated");
        var resource = plan.Resources.AddWork("Generated");
        plan.NormalizeDisplayIds(overwriteExplicit: false);
        Assert.Equal(1, task.DisplayId);
        Assert.Equal(1, resource.DisplayId);
        Assert.Equal(2, plan.AllTasks.First().DisplayId);
        Assert.Equal(2, plan.Resources.First().DisplayId);
    }

    private static ProjectSaveOptions Native(ProjectFileFormat format = ProjectFileFormat.Mpp14, bool allowLoss = false) =>
        new ProjectSaveOptions { Format = format, LossPolicy = allowLoss ? OfficeLossPolicy.Report : OfficeLossPolicy.Fail };

    [Fact]
    public async Task GlobalTemplateFileStreamCannotBeReadOrReplacedAsADocument() {
        string directory = Directory.CreateDirectory(Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N"))).FullName;
        string path = Path.Combine(directory, "GLOBAL.MPT");
        try {
            using var source = Create();
            var options = Native(ProjectFileFormat.Mpt14);
            using var template = new MemoryStream();
            source.Save(template, options);
            byte[] original = template.ToArray();
            File.WriteAllBytes(path, original);
            using (var stream = File.Open(path, FileMode.Open, FileAccess.ReadWrite)) {
                stream.Position = 9;
                var load = new ProjectLoadOptions { SourceName = "named-copy.mpt" };
                Assert.Throws<NotSupportedException>(() => ProjectDocument.Load(stream, load));
                await Assert.ThrowsAsync<NotSupportedException>(() => ProjectDocument.LoadAsync(stream, load));
                Assert.Throws<NotSupportedException>(() => ProjectDocument.CreateFromTemplate(stream, load));
                Assert.Throws<NotSupportedException>(() => ProjectNativeInfo.Read(stream, load));
                Assert.Throws<NotSupportedException>(() => ProjectDocument.Create(stream));
                source.Tasks.GetByUid(2).Name = "Change";
                Assert.Throws<NotSupportedException>(() => source.Save(stream, options));
                await Assert.ThrowsAsync<NotSupportedException>(() => source.SaveAsync(stream, options));
                Assert.Equal(9, stream.Position);
            }
            Assert.Equal(original, File.ReadAllBytes(path));
        } finally {
            File.Delete(path);
            Directory.Delete(directory);
        }
    }

    [Theory]
    [InlineData(ProjectFileFormat.Mpp12)]
    [InlineData(ProjectFileFormat.Mpp14)]
    public void NewPlanSavesAfterADateOnlyCalculation(ProjectFileFormat format) {
        using var document = ProjectDocument.Create();
        document.Settings.StartDate = new DateTime(2026, 10, 5, 8, 0, 0);
        document.Calendar = document.Calendars.AddStandardWorkingWeek();
        var design = document.Tasks.Add("Design");
        design.Duration = ProjectDuration.WorkingDays(3);
        var build = document.Tasks.Add("Build");
        build.Duration = ProjectDuration.WorkingDays(5);
        document.Dependencies.Add(design, build);
        document.Recalculate();

        using var output = new MemoryStream();
        document.Save(output, new ProjectSaveOptions { Format = format });

        using var reloaded = ProjectDocument.Load(new MemoryStream(output.ToArray()));
        var saved = reloaded.Tasks.Single(task => task.Name == "Build");
        Assert.Equal(build.Start, saved.Start);
        Assert.Equal(build.Finish, saved.Finish);
        Assert.Equal(2, saved.DisplayId);
    }

    [Theory]
    [InlineData(ProjectFileFormat.Mpp14)]
    [InlineData(ProjectFileFormat.Mpt14)]
    public void CalculatedDelayKeepsEligibleStartAndZeroSlackOnStrictSave(ProjectFileFormat format) {
        var monday = new DateTime(2026, 10, 5, 8, 0, 0);
        using var document = ProjectDocument.Create();
        document.Settings.StartDate = monday;
        document.Calendar = document.Calendars.AddStandardWorkingWeek();
        var task = document.Tasks.Add("Delayed");
        task.Duration = ProjectDuration.WorkingDays(1);
        task.LevelingDelay = ProjectDuration.ElapsedHours(1.5m);
        document.Recalculate(new ProjectScheduleOptions { CalculateAssignments = true });
        using var output = new MemoryStream();
        document.Save(output, Native(format));
        var original = output.ToArray();
        using var reload = format == ProjectFileFormat.Mpt14
            ? ProjectDocument.CreateFromTemplate(output)
            : ProjectDocument.Load(new MemoryStream(original));
        var copy = reload.Tasks.GetByUid(task.Uid);
        Assert.Equal(monday, copy.EarlyStart);
        Assert.Equal(monday.AddMinutes(90), copy.Start);
        Assert.Equal(monday.AddDays(1).AddMinutes(90), copy.Finish);
        Assert.Equal(0m, copy.TotalSlackMinutes);
        Assert.Equal(ProjectNativeEditSupport.Rebuild, reload.Inspect().NativeEditSupport);

        var review = reload.Tasks.Add("Review");
        review.Duration = ProjectDuration.WorkingDays(1);
        reload.Dependencies.Add(copy, review);
        reload.Recalculate(new ProjectScheduleOptions { CalculateAssignments = true });
        using var edited = new MemoryStream();
        reload.Save(edited);
        using var next = ProjectDocument.Load(new MemoryStream(edited.ToArray()));
        Assert.Equal(monday.AddDays(1).AddMinutes(90), next.Tasks.GetByUid(review.Uid).Start);
        Assert.Equal(task.LevelingDelay, next.Tasks.GetByUid(task.Uid).LevelingDelay);
        Assert.Empty(next.Assignments);
        Assert.False(next.NativeInfo!.IsTemplate);
        Assert.Equal(original, output.ToArray());

        // A nonzero compound header CLSID is outside the writer profile even with an unchanged producer label.
        original[8] = 1;
        using var foreign = ProjectDocument.CreateFromTemplate(new MemoryStream(original));
        Assert.NotEqual(ProjectNativeEditSupport.Rebuild, foreign.Inspect().NativeEditSupport);
        foreign.Tasks.Add("Extra");
        Assert.Contains(foreign.AssessSave().Diagnostics, d => d.Code == "PROJECT_NATIVE_STRUCTURAL_OPAQUE");
    }

    [Fact]
    public void ElapsedTaskDelayRoundTripsAndWorkingDelayCannotBeSilentlyReinterpreted() {
        using var document = Create();
        var task = document.Tasks.GetByUid(2);
        task.LevelingDelay = ProjectDuration.WorkingHours(1);
        Assert.Contains(document.AssessSave(Native()).Diagnostics, d => d.Code == "PROJECT_NATIVE_LEVELING_PROFILE");
        task.LevelingDelay = ProjectDuration.ElapsedHours(1.5m);
        using var output = new MemoryStream();
        document.Save(output, Native());
        using var reload = ProjectDocument.Load(new MemoryStream(output.ToArray()));
        Assert.Equal(task.LevelingDelay, reload.Tasks.GetByUid(2).LevelingDelay);
    }

    [Fact]
    public void NewNativeDocumentNeedsNoSourceAndRetainsItsMappedModel() {
        using var document = Create();
        document.Tasks.GetByUid(2).Baselines.Single().FixedCost = 25.75m;
        Assert.Null(document.NativeInfo);
        using var output = new MemoryStream(); document.Save(output, Native());
        using var reload = ProjectDocument.Load(new MemoryStream(output.ToArray()));
        Assert.Equal("MPP14", reload.NativeInfo!.Generation); Assert.False(reload.NativeInfo.IsTemplate);
        var task = reload.Tasks.GetByUid(2);
        Assert.Equal("Design café / Łódź / 日本語", task.Name); Assert.Equal(1, task.Parent!.Uid);
        Assert.Equal(ProjectDuration.WorkingDays(1), task.Duration); Assert.Equal(800m, task.Baselines.Single().Cost);
        Assert.Equal(25.75m, task.Baselines.Single().FixedCost);
        Assert.Equal("Independent authoring", task.CustomFields.Single().Value);
        Assert.Equal("Work area", reload.CustomFields.Single().Alias);
        Assert.Equal(480m, reload.Assignments.Single().Work!.Value.Minutes);
        Assert.Equal("Engineer", reload.Assignments.Single().Resource!.Name);
        Assert.Equal("Maintenance", reload.Calendar!.Exceptions.Single().Name);
        Assert.Equal(new DateTime(2026, 10, 12), reload.Calendar.Exceptions.Single().FromDate);
        using var again = new MemoryStream(); document.Save(again, Native()); Assert.Equal(output.ToArray(), again.ToArray());
    }

    [Fact]
    public void XmlToNativeAndNativeToXmlHaveIndependentLossAssessment() {
        using var source = Create();
        foreach (var task in source.AllTasks.Where(item => item.Duration.HasValue && !item.RemainingDuration.HasValue)) task.RemainingDuration = task.Duration;
        string xml = source.ToXml();
        using var parsed = ProjectDocument.Parse(xml);
        using var output = new MemoryStream(); parsed.Save(output, Native(allowLoss: true));
        using var native = ProjectDocument.Load(new MemoryStream(output.ToArray()));
        var report = native.AssessSave(Native(ProjectFileFormat.Xml));
        Assert.Contains(report.Diagnostics, d => d.Code == "PROJECT_NATIVE_PRESENTATION_LOSS");
        Assert.Contains(report.Diagnostics, d => d.Code == "PROJECT_NATIVE_CURVE_LOSS");
        Assert.ThrowsAny<InvalidOperationException>(() => native.ToXml());
        using var converted = ProjectDocument.Parse(native.ToXml(Native(ProjectFileFormat.Xml, true)));
        Assert.Equal("Design café / Łódź / 日本語", converted.Tasks.GetByUid(2).Name);
        Assert.Equal(800m, converted.Tasks.GetByUid(2).Baselines.Single().Cost);
    }

    [Fact]
    public void TemplateCreationDoesNotAssociateTheSourceAsAnOutput() {
        using var source = Create(); using var bytes = new MemoryStream(); source.Save(bytes, Native(ProjectFileFormat.Mpt14));
        byte[] original = bytes.ToArray();
        using var template = ProjectDocument.Load(new MemoryStream(original)); Assert.True(template.NativeInfo!.IsTemplate);
        using var project = ProjectDocument.CreateFromTemplate(bytes);
        Assert.Throws<InvalidOperationException>(() => project.Save());
        project.Tasks.GetByUid(2).Name = "Template instance";
        using var output = new MemoryStream(); project.Save(output);
        using var reload = ProjectDocument.Load(new MemoryStream(output.ToArray()));
        Assert.False(reload.NativeInfo!.IsTemplate); Assert.Equal("Template instance", reload.Tasks.GetByUid(2).Name);
        Assert.Equal(original, bytes.ToArray());
        Assert.Throws<NotSupportedException>(() => ProjectDocument.Create("Global.mpt"));
        Assert.Throws<ArgumentException>(() => source.AssessSave("mismatch.xml", Native()));
    }

    [Fact]
    public void AllowedOmissionsRemainVisibleOnSubsequentSavesOfTheCurrentModel() {
        using var document = Create(); document.Tasks.GetByUid(2).Notes = "Note with\0embedded null";
        var report = document.AssessSave(Native());
        Assert.Contains(report.Diagnostics, d => d.Code == "PROJECT_NATIVE_FIELD_LOSS" && d.Location?.EndsWith("/Notes", StringComparison.Ordinal) == true);
        using var output = new MemoryStream();
        Assert.ThrowsAny<InvalidOperationException>(() => document.Save(output, Native()));
        document.Save(output, Native(allowLoss: true));
        Assert.True(document.AssessSave(Native()).HasLoss);
        using var second = new MemoryStream(); Assert.ThrowsAny<InvalidOperationException>(() => document.Save(second, Native()));
        document.Tasks.GetByUid(2).Notes = null;
        Assert.DoesNotContain(document.AssessSave(Native()).Diagnostics, d => d.Code == "PROJECT_NATIVE_FIELD_LOSS");
        document.Save(second, Native());
    }

    [Fact]
    public void NativeCalendarOwnershipAndOutputBoundsAreExplicit() {
        using var document = Create(); var resource = document.Resources.GetByUid(1);
        resource.Calendar = document.Calendar;
        Assert.Contains(document.AssessSave(Native()).Diagnostics, d => d.Code == "PROJECT_NATIVE_RESOURCE_CALENDAR");
        using var target = new MemoryStream(); Assert.Throws<InvalidDataException>(() => document.Save(target, Native())); Assert.Empty(target.ToArray());
        resource.Calendar = document.Calendars.Single(c => c.Name == "Engineer");
        Assert.Equal("MaxOutputBytes", Assert.Throws<OfficeLimitExceededException>(() => document.Save(target, new ProjectSaveOptions { Format = ProjectFileFormat.Mpp14, MaxOutputBytes = 128 })).LimitName);
        Assert.Empty(target.ToArray());
    }

    [Fact]
    public void NativeAssessmentBoundsFindingsAndReportsInvalidCreationValues() {
        using var document = Create(); document.Settings.StartDate = new DateTime(2026, 10, 5, 8, 0, 1);
        Assert.Contains(document.AssessSave(Native()).Diagnostics, d => d.Severity == OfficeDiagnosticSeverity.Error);
        document.Settings.StartDate = new DateTime(2026, 10, 5, 8, 0, 0);
        document.Properties.Title = "Invalid\0title";
        Assert.Contains(document.AssessSave(Native()).Diagnostics, d => d.Code == "PROJECT_NATIVE_METADATA_VALUE");
        document.Properties.Title = "Valid";
        for (int i = 0; i < 1010; i++) document.Tasks.Add("Task " + i).Notes = "Note with\0embedded null";
        var report = document.AssessSave(Native());
        Assert.True(report.HasErrors); Assert.Contains(report.Diagnostics, d => d.Code == "PROJECT_NATIVE_DIAGNOSTICS_TRUNCATED");
        Assert.InRange(report.Diagnostics.Count, 1001, 1005);
    }

    [Fact]
    public void DurationFormatsMustAgreeEvenWithoutMainDuration() {
        using var document = Create(); var task = document.Tasks.GetByUid(2);
        task.Duration = null; task.ActualDuration = ProjectDuration.WorkingHours(1); task.RemainingDuration = ProjectDuration.ElapsedHours(1);
        Assert.Contains(document.AssessSave(Native()).Diagnostics, d => d.Code == "PROJECT_NATIVE_DURATION_FORMAT");
        using var output = new MemoryStream();
        Assert.Throws<InvalidDataException>(() => document.Save(output, Native())); Assert.Empty(output.ToArray());
    }

    [Fact]
    public void FixedCostOnlyBaselinesDistinguishVariableSlotsFromTheDefaultZero() {
        using var document = Create();
        var task = document.Tasks.GetByUid(2);
        task.Baselines.Remove(task.Baselines.Single());
        foreach (int number in new[] { 0, 1, 10 }) {
            var baseline = task.Baselines.Add();
            baseline.Number = number;
            baseline.FixedCost = number == 1 ? 0m : 25.75m + number;
        }
        using var output = new MemoryStream();
        document.Save(output, Native());
        using var reopened = ProjectDocument.Load(new MemoryStream(output.ToArray()));
        var saved = reopened.Tasks.GetByUid(2).Baselines;
        Assert.Equal(new[] { (0, 25.75m), (1, 0m), (10, 35.75m) },
            saved.Select(b => (b.Number!.Value, b.FixedCost!.Value)));

        task.Baselines[0].FixedCost = 0m;
        Assert.Contains(document.AssessSave(Native()).Diagnostics, d => d.Code == "PROJECT_NATIVE_BASELINE_EMPTY");
        using var rejected = new MemoryStream();
        Assert.Throws<OfficeConversionException>(() => document.Save(rejected, Native()));
        Assert.Equal(0, rejected.Length);
        document.Save(rejected, Native(allowLoss: true));
        using var accepted = ProjectDocument.Load(new MemoryStream(rejected.ToArray()));
        Assert.Equal(new int?[] { 1, 10 }, accepted.Tasks.GetByUid(2).Baselines.Select(b => b.Number));
    }

    [Fact]
    public void DurationOnlyBaselinesSurviveNativeLoadAndClone() {
        using var document = Create(); var task = document.Tasks.GetByUid(2); task.Baselines.Remove(task.Baselines.Single());
        for (int i = 0; i <= 10; i++) { var baseline = task.Baselines.Add(); baseline.Number = i; baseline.Duration = ProjectDuration.WorkingDays(i + 1); }
        using var output = new MemoryStream(); document.Save(output, Native());
        using var loaded = ProjectDocument.Load(new MemoryStream(output.ToArray()));
        using var clone = document.Clone(Native());
        foreach (var result in new[] { loaded, clone }) {
            var baselines = result.Tasks.GetByUid(2).Baselines.OrderBy(b => b.Number).ToArray(); Assert.Equal(11, baselines.Length);
            for (int i = 0; i <= 10; i++) Assert.Equal(ProjectDuration.WorkingDays(i + 1), baselines[i].Duration);
        }
    }

    [Fact]
    public void RecalculationTracksGeneratedDisplayIdsWithoutOverwritingExplicitOnes() {
        using var project = ProjectDocument.Create();
        project.Settings.StartDate = new DateTime(2026, 10, 5, 8, 0, 0);
        project.Calendar = project.Calendars.AddStandardWorkingWeek();
        project.Name = "Rows";
        var parent = project.Tasks.AddSummary("Phase");
        parent.Children.Add("Design").Duration = ProjectDuration.WorkingDays(1);
        var next = project.Tasks.Add("Release");
        next.Duration = ProjectDuration.WorkingDays(1);
        var options = new ProjectScheduleOptions { CalculateAssignments = true };
        project.Recalculate(options);
        Assert.Equal(3, next.DisplayId);
        parent.Children.Add("Review").Duration = ProjectDuration.WorkingDays(1);
        project.Recalculate(options);
        Assert.Equal(4, next.DisplayId);
        using var saved = new MemoryStream();
        project.Save(saved, Native());
        using var copy = ProjectDocument.Load(saved);
        Assert.Equal(4, copy.Tasks.GetByUid(next.Uid).DisplayId);
        next.DisplayId = 4;
        parent.Children.Add("Sign-off").Duration = ProjectDuration.WorkingDays(1);
        project.Recalculate(options);
        Assert.Contains(project.AssessSave(Native()).Diagnostics, d => d.Code == "PROJECT_NATIVE_DISPLAY_ORDER");
        project.NormalizeDisplayIds();
        Assert.Equal(5, next.DisplayId);
    }

    [Fact]
    public void CalculatedDeliveryPersistsFlatWorkAndDerivedZeroSlackUnderStrictSave() {
        using var document = ProjectDocument.Create();
        document.Settings.StartDate = new DateTime(2026, 10, 5, 8, 0, 0);
        document.Calendar = document.Calendars.AddStandardWorkingWeek();
        document.Name = "Delivery";
        var engineer = document.Resources.AddWork("Engineer");
        var phase = document.Tasks.AddSummary("Delivery");
        var design = phase.Children.Add("Design");
        design.Duration = ProjectDuration.WorkingDays(3);
        var build = phase.Children.Add("Build");
        build.Duration = ProjectDuration.WorkingDays(5);
        document.Dependencies.Add(design, build);
        var assignment = document.Assignments.Add(build, engineer, ProjectUnits.Percent(50));
        document.Recalculate(new ProjectScheduleOptions { CalculateAssignments = true });
        var options = Native();
        var report = document.AssessSave(options);
        Assert.False(report.HasLoss);
        using var output = new MemoryStream();
        document.Save(output, options);
        using var loaded = ProjectDocument.Load(output);
        Assert.False(loaded.Settings.ExternallyEdited);
        var task = loaded.Tasks.GetByUid(build.Uid);
        Assert.Equal(0m, task.TotalSlackMinutes);
        var work = Assert.Single(loaded.Assignments);
        Assert.Equal(0, work.PercentWorkComplete);
        Assert.Equal(1200m, work.RemainingWork?.Minutes);
        Assert.Equal(.5m, work.Units?.Value);
        var interval = Assert.Single(work.TimephasedData);
        Assert.Equal(new DateTime(2026, 10, 8, 8, 0, 0), interval.Start);
        Assert.Equal(new DateTime(2026, 10, 14, 17, 0, 0), interval.Finish);
        Assert.Equal(TimeSpan.FromHours(20), System.Xml.XmlConvert.ToTimeSpan(interval.Value!));

        // A stream save alone does not rebind the document. Exercise a real associated file save.
        string file = System.IO.Path.Combine(System.IO.Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".mpp");
        try {
            document.Save(file);
            var deploy = phase.Children.Add("Deploy");
            deploy.Duration = ProjectDuration.WorkingDays(1);
            document.Dependencies.Add(build, deploy);
            document.Recalculate(new ProjectScheduleOptions { CalculateAssignments = true });
            document.Save();
            using var final = ProjectDocument.Load(file);
            Assert.Equal(new DateTime(2026, 10, 15, 17, 0, 0), final.Tasks.GetByUid(deploy.Uid).Finish);
            Assert.Equal(2, final.Dependencies.Count);
            Assert.Equal(1200m, Assert.Single(final.Assignments).Work?.Minutes);
            var review = final.Tasks.GetByUid(phase.Uid).Children.Add("Review");
            review.Duration = ProjectDuration.WorkingDays(1);
            final.Dependencies.Add(final.Tasks.GetByUid(deploy.Uid), review);
            final.Recalculate(new ProjectScheduleOptions { CalculateAssignments = true });
            final.Save();
            using var verified = ProjectDocument.Load(file);
            Assert.Equal(new DateTime(2026, 10, 16, 17, 0, 0), verified.Tasks.GetByUid(review.Uid).Finish);

            // The producer label survives an opaque change to the compound file.
            var changed = File.ReadAllBytes(file);
            changed[8] = 1;
            using var foreign = ProjectDocument.Load(new MemoryStream(changed));
            Assert.Contains(foreign.CalculateSchedule(new ProjectScheduleOptions { CalculateAssignments = true }).Report.Diagnostics,
                d => d.Code == "PROJECT_NATIVE_ASSIGNMENT_PROFILE");
        } finally {
            File.Delete(file);
        }

        // Preserve the total while moving work between shifts. A flat record cannot represent this.
        assignment.TimephasedData[0].Value = "PT1H";
        assignment.TimephasedData[2].Value = "PT3H";
        Assert.Contains(document.AssessSave(options).Diagnostics, d => d.Code == "PROJECT_NATIVE_FIELD_LOSS" &&
            d.Location?.Contains("/Timephased") == true);
    }

    [Fact]
    public void NonzeroSlackRequiresExplicitOmissionWhenThereIsNoNativeField() {
        using var document = Create(); document.Recalculate();
        document.Tasks.GetByUid(2).TotalSlackMinutes = 30;
        var report = document.AssessSave(Native());
        Assert.False(report.HasErrors);
        Assert.Contains(report.Diagnostics, d => d.Code == "PROJECT_NATIVE_FIELD_LOSS" && d.Location?.EndsWith("/TotalSlackMinutes", StringComparison.Ordinal) == true);
        using var output = new MemoryStream(); Assert.ThrowsAny<InvalidOperationException>(() => document.Save(output, Native()));
        document.Save(output, Native(allowLoss: true));
        using var loaded = ProjectDocument.Load(new MemoryStream(output.ToArray()));
        Assert.Equal(document.Tasks.GetByUid(2).Finish, loaded.Tasks.GetByUid(2).Finish);
    }

    [Fact]
    public void UnmappedAssignmentCachesUseTheExplicitOmissionPolicy() {
        using var document = Create(); var assignment = document.Assignments.Single();
        assignment.PercentWorkComplete = 50; assignment.ActualStart = assignment.Start; assignment.ActualFinish = assignment.Finish;
        var report = document.AssessSave(Native()); Assert.False(report.HasErrors);
        foreach (string field in new[] { "PercentWorkComplete", "ActualStart", "ActualFinish" })
            Assert.Contains(report.Diagnostics, d => d.Code == "PROJECT_NATIVE_FIELD_LOSS" && d.Location?.EndsWith("/" + field, StringComparison.Ordinal) == true);
        using var output = new MemoryStream(); Assert.ThrowsAny<InvalidOperationException>(() => document.Save(output, Native()));
        document.Save(output, Native(allowLoss: true));
    }

    internal static ProjectDocument Create() {
        var document = ProjectDocument.Create(); document.Name = "Native project"; document.Properties.Title = "Native title";
        document.Settings.StartDate = new DateTime(2026, 10, 5, 8, 0, 0); document.Settings.ScheduleFromStart = true;
        document.Calendar = document.Calendars.AddStandardWorkingWeek();
        var summary = document.Tasks.AddSummary("Delivery"); summary.DisplayId = 1;
        var task = summary.Children.Add("Design café / Łódź / 日本語"); task.DisplayId = 2;
        summary.IsManual = false; summary.IsActive = true; summary.IsNull = false; summary.IsMilestone = false; summary.IsCritical = false; summary.EffortDriven = false;
        task.IsManual = false; task.IsActive = true; task.IsNull = false; task.IsMilestone = false; task.IsCritical = false; task.EffortDriven = false;
        task.Duration = ProjectDuration.WorkingDays(1); task.Start = document.Settings.StartDate; task.Finish = task.Start.Value.AddHours(9);
        var resource = document.Resources.AddWork("Engineer"); resource.DisplayId = 1; resource.IsNull = false; resource.Calendar = document.Calendars.Add("Engineer", document.Calendar);
        resource.StandardRate = 100; resource.MaxUnits = ProjectUnits.Percent(100);
        var assignment = document.Assignments.Add(task, resource); assignment.Units = ProjectUnits.Percent(100); assignment.Work = ProjectWork.Hours(8);
        assignment.Start = task.Start; assignment.Finish = task.Finish; assignment.RemainingWork = assignment.Work;
        var baseline = task.Baselines.Add(); baseline.Number = 0; baseline.Start = task.Start; baseline.Finish = task.Finish;
        baseline.Duration = task.Duration; baseline.Work = ProjectWork.Hours(8); baseline.Cost = 800;
        var definition = document.CustomFields.Add(); definition.FieldId = "188743731"; definition.FieldName = "Text1"; definition.Alias = "Work area";
        var value = task.CustomFields.Add(); value.FieldId = definition.FieldId; value.Value = "Independent authoring";
        var exception = document.Calendar.Exceptions.Add(); exception.Name = "Maintenance";
        exception.FromDate = new DateTime(2026, 10, 12); exception.ToDate = exception.FromDate.Value.AddHours(23).AddMinutes(59); exception.IsWorking = false;
        return document;
    }
}
