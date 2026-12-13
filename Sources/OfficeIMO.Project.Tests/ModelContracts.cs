namespace OfficeIMO.Project.Tests;

public class ModelContracts {
    [Fact]
    public void DeepCloneRequiresExplicitLimitsAndKeepsTheWholeHierarchy() {
        using var document = ProjectDocument.Create();
        var task = document.Tasks.Add("Root");
        for (int i = 1; i < 130; i++) task = task.Children.Add("Level " + i);
        Assert.Throws<InvalidDataException>(() => document.Clone());
        var limits = new ProjectLoadOptions { MaxOutlineDepth = 130 };
        Assert.Throws<OperationCanceledException>(() => document.Clone(null, limits, new CancellationToken(true)));
        using var clone = document.Clone(loadOptions: limits);
        Assert.Equal(130, clone.AllTasks.Count());
        Assert.Equal(task.Uid, clone.AllTasks.Last().Uid);
        Assert.Equal(129, clone.AllTasks.Last().Parent!.Uid);
    }

    [Fact]
    public void PropertiesAndChainableMutationsAuthorTheSameProject() {
        using var normal = ProjectDocument.Create();
        normal.Name = "Delivery";
        normal.Settings.StartDate = new DateTime(2026, 10, 5, 8, 0, 0);
        normal.Settings.ScheduleFromStart = true;
        normal.Calendar = normal.Calendars.AddStandardWorkingWeek();
        var resource = normal.Resources.AddWork("Engineer");
        resource.StandardRate = 125;
        var summary = normal.Tasks.AddSummary("Delivery");
        var design = summary.Children.Add("Design");
        design.Duration = ProjectDuration.WorkingDays(3);
        var build = summary.Children.Add("Build");
        build.Duration = ProjectDuration.WorkingDays(5);
        normal.Dependencies.Add(design, build);
        normal.Assignments.Add(build, resource, ProjectUnits.Percent(50));

        using var fluent = ProjectDocument.Create().StartsOn(new DateTime(2026, 10, 5, 8, 0, 0)).StandardWorkingWeek();
        fluent.Name = "Delivery";
        fluent.Resources.AddWork("Engineer").Alias("engineer").StandardRate(125);
        var phase = fluent.Tasks.AddSummary("Delivery").Alias("delivery");
        phase.Children.Add("Design").Alias("design").Duration(ProjectDuration.WorkingDays(3));
        phase.Children.Add("Build").Alias("build").Duration(ProjectDuration.WorkingDays(5)).After("design").Assign("engineer", ProjectUnits.Percent(50));
        fluent.ResolveReferences();
        var allowXml = new ProjectSaveOptions { LossPolicy = OfficeLossPolicy.Report };
        Assert.Equal(normal.ToXml(allowXml), fluent.ToXml(allowXml));
        fluent.Tasks.GetByUid(build.Uid).Notes = "Mixed normal/fluent edit";
        using var copy = ProjectDocument.Parse(fluent.ToXml(allowXml));
        Assert.Equal("Mixed normal/fluent edit", copy.Tasks.GetByUid(build.Uid).Notes);
        Assert.Equal(0.5m, copy.Assignments.Single().Units!.Value.Value);
    }

    [Fact]
    public void TaskAndResourceVerbsWriteTheSameProjectAsProperties() {
        var start = new DateTime(2026, 10, 5, 8, 0, 0);
        var finish = new DateTime(2026, 10, 9, 17, 0, 0);

        using var normal = ProjectDocument.Create();
        var normalCalendar = normal.Calendars.AddStandardWorkingWeek("Shifts");
        var task = normal.Tasks.Add("Draft");
        task.Name = "Build";
        task.Work = ProjectWork.Hours(40);
        task.Start = start;
        task.Finish = finish;
        task.IsManual = true;
        task.Notes = "Manual estimate";
        task.Calendar = normalCalendar;
        var gate = normal.Tasks.Add("Gate");
        gate.IsMilestone = true;
        gate.Duration = ProjectDuration.WorkingMinutes(0);
        var steel = normal.Resources.AddWork("Draft");
        steel.Name = "Steel";
        steel.Type = ProjectResourceType.Material;
        steel.MaterialLabel = "t";
        var engineer = normal.Resources.AddWork("Engineer");
        engineer.MaxUnits = ProjectUnits.Percent(50);
        engineer.Calendar = normalCalendar;

        using var fluent = ProjectDocument.Create();
        var fluentCalendar = fluent.Calendars.AddStandardWorkingWeek("Shifts");
        fluent.Tasks.Add("Draft").Name("Build").Work(ProjectWork.Hours(40)).Dates(start, finish).Manual().Notes("Manual estimate").Calendar(fluentCalendar);
        fluent.Tasks.Add("Gate").Milestone();
        fluent.Resources.AddWork("Draft").Name("Steel").Material("t");
        fluent.Resources.AddWork("Engineer").MaxUnits(ProjectUnits.Percent(50)).Calendar(fluentCalendar);

        var allowXml = new ProjectSaveOptions { LossPolicy = OfficeLossPolicy.Report };
        Assert.Equal(normal.ToXml(allowXml), fluent.ToXml(allowXml));
        Assert.Same(fluentCalendar, fluent.Tasks.Single(t => t.Name == "Build").Calendar);
    }

    [Fact]
    public void StableIdentitiesSurviveMoveCloneAndCascadeRemoval() {
        using var document = ProjectDocument.Create();
        var summary = document.Tasks.AddSummary("Phase");
        var child = summary.Children.Add("Repeated name");
        var sibling = document.Tasks.Add("Repeated name");
        var resource = document.Resources.AddWork("Engineer");
        document.Assignments.Add(child, resource);
        document.Dependencies.Add(child, sibling);
        int uid = child.Uid;
        Assert.Throws<InvalidOperationException>(() => document.Tasks.Remove(summary));
        Assert.Throws<ArgumentException>(() => summary.MoveTo(child));
        child.MoveTo(null);
        Assert.Equal(uid, child.Uid);
        Assert.Same(child, document.Tasks.GetByUid(uid));
        using var clone = document.Clone();
        clone.Tasks.GetByUid(uid).Name = "Clone only";
        Assert.Equal("Repeated name", child.Name);
        Assert.True(document.Tasks.Remove(child, ProjectRemovalMode.Cascade));
        Assert.Empty(document.Assignments);
        Assert.Empty(document.Dependencies);
        Assert.Throws<InvalidOperationException>(() => child.Name = "Removed");
        Assert.Throws<System.Collections.Generic.KeyNotFoundException>(() => document.Tasks.GetByUid(uid));
        Assert.True(document.Tasks.Add("Next").Uid > uid);
    }

    [Fact]
    public void RemovedOwnersInvalidateNestedCollectionsAndPreviouslyReturnedChildren() {
        using var document = ProjectDocument.Create();
        var task = document.Tasks.Add("Task");
        var baseline = task.Baselines.Add();
        baseline.Number = 0;
        var interval = baseline.TimephasedData.Add();
        document.Tasks.Remove(task);
        Assert.Throws<InvalidOperationException>(() => baseline.Cost = 2);
        Assert.Throws<InvalidOperationException>(() => interval.Value = "PT8H0M0S");
        Assert.Throws<InvalidOperationException>(() => baseline.TimephasedData.Add());
        Assert.Throws<InvalidOperationException>(() => task.Baselines.Add());
        var calendar = document.Calendars.AddStandardWorkingWeek();
        var weekday = calendar.WeekDays.First(d => d.Day == DayOfWeek.Monday);
        var range = weekday.WorkingTimes[0];
        calendar.WeekDays.Remove(weekday);
        Assert.Throws<InvalidOperationException>(() => range.From = TimeSpan.Zero);
        document.Calendars.Remove(calendar);
        Assert.Throws<InvalidOperationException>(() => calendar.SetWorkingDay(DayOfWeek.Monday));
    }

    [Fact]
    public void CrossDocumentReferencesAndCalendarCyclesAreRejectedWithoutPartialChanges() {
        using var document = ProjectDocument.Create();
        using var other = ProjectDocument.Create();
        var task = document.Tasks.Add("Task");
        var foreign = other.Tasks.Add("Foreign");
        Assert.Throws<ArgumentException>(() => document.Dependencies.Add(task, foreign));
        Assert.Throws<ArgumentException>(() => document.Assignments.Add(task, other.Resources.AddWork("Foreign")));
        Assert.Throws<ArgumentException>(() => task.MoveTo(foreign));
        var parent = document.Calendars.Add("Base");
        var child = document.Calendars.Add("Child", parent);
        Assert.Throws<ArgumentException>(() => parent.BaseCalendar = child);
        Assert.Null(parent.BaseCalendar);
        Assert.Empty(document.Dependencies);
        Assert.Empty(document.Assignments);
    }

    [Fact]
    public void PendingReferencesCannotDisappearThroughUnchangedNativeSave() {
        var path = ProjectNativeTests.Fixture("Workshop.mpp", "DesktopTaskNotes");
        using var document = ProjectDocument.Load(path);
        document.Tasks.GetByUid(2).Assign("engineer");
        using var output = new MemoryStream();
        var options = new ProjectSaveOptions { LossPolicy = OfficeLossPolicy.Report };
        Assert.Throws<InvalidDataException>(() => document.Save(output, options));
        Assert.Equal(0, output.Length);
        Assert.True(document.IsModified);
        Assert.Contains(document.AssessSave(options).Diagnostics, d => d.Code == "PROJECT_PENDING_REFERENCES");
        document.DiscardPendingReferences();
        Assert.False(document.IsModified);
        document.Save(output);
        Assert.Equal(File.ReadAllBytes(path), output.ToArray());
    }

    [Fact]
    public void ForwardReferencesResolveTogetherAndMissingAliasesDoNotAddPartialLinks() {
        using var document = ProjectDocument.Create();
        document.Tasks.Add("First").Alias("first").After("second");
        document.Tasks.Add("Second").Alias("second").After("missing");
        Assert.Contains(document.Validate().Diagnostics, d => d.Code == "PROJECT_PENDING_REFERENCES");
        Assert.Throws<InvalidOperationException>(() => document.ResolveReferences());
        Assert.Empty(document.Dependencies);
        document.Tasks.Add("Third").Alias("missing");
        document.ResolveReferences();
        Assert.Equal(2, document.Dependencies.Count);
        Assert.Same(document.Tasks[1], document.Dependencies[0].Predecessor);
    }

    [Fact]
    public void DeferredAssignmentsValidateBeforeAnyPendingRelationshipIsAdded() {
        using var document = ProjectDocument.Create();
        document.Tasks.Add("Predecessor").Alias("before");
        var task = document.Tasks.Add("Successor").After("before").Assign("engineer");
        Assert.Throws<InvalidOperationException>(() => document.ResolveReferences());
        Assert.Empty(document.Dependencies);
        Assert.Empty(document.Assignments);
        var resource = document.Resources.AddWork("Engineer").Alias("engineer");
        Assert.Same(document, document.ResolveReferences());
        Assert.Same(resource, Assert.Single(document.Assignments).Resource);
        Assert.Single(document.Dependencies);
        Assert.Null(task.Start);
        task.Assign("engineer");
        Assert.Throws<InvalidOperationException>(() => document.ResolveReferences());
        Assert.Single(document.Assignments);
        Assert.Single(document.Dependencies);
    }

    [Fact]
    public void BatchRevisionsAndReportsDescribeStoredValuesWithoutCalculation() {
        using var document = ProjectDocument.Create();
        long initial = document.Revision;
        using (document.BeginUpdate()) {
            var task = document.Tasks.Add("Task");
            task.Duration = ProjectDuration.WorkingDays(5);
            using (document.BeginUpdate()) task.Notes = "Batch";
            Assert.Equal(initial, document.Revision);
            Assert.Throws<InvalidOperationException>(() => document.ToXml());
        }
        Assert.Equal(initial + 1, document.Revision);
        Assert.True(document.IsScheduleStale);
        Assert.Null(document.Tasks[0].Start);
        var report = document.Validate();
        document.Tasks[0].PercentComplete = 101;
        Assert.Equal(initial + 1, report.ModelRevision);
        Assert.False(report.HasErrors);
        Assert.True(document.Validate().HasErrors);
        Assert.Throws<InvalidDataException>(() => document.ToXml());
    }
}
