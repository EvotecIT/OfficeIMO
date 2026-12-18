namespace OfficeIMO.Project.Tests;

public sealed class ProjectComparisonTests {
    [Fact]
    public void ReplacementsNeverInheritRemovedIdentitiesOrReceiveTheirEdits() {
        using var ancestor = ProjectDocument.Create();
        var original = ancestor.Tasks.Add("Original");
        var resource = ancestor.Resources.AddWork("Original");
        var calendar = ancestor.Calendars.AddStandardWorkingWeek();
        var assignment = ancestor.Assignments.Add(original, resource, ProjectUnits.Percent(100));
        using var local = ancestor.Clone();
        using var incoming = ancestor.Clone();
        local.Assignments.Remove(local.Assignments[0]);
        local.Tasks.Remove(local.Tasks[0]);
        local.Resources.Remove(local.Resources[0]);
        local.Calendars.Remove(local.Calendars[0]);
        using var replacement = local.Clone();
        foreach (var copy in new[] { local, replacement }) {
            var newer = copy.Tasks.Add("Replacement");
            var worker = copy.Resources.AddWork("Replacement");
            var week = copy.Calendars.AddStandardWorkingWeek();
            var allocation = copy.Assignments.Add(newer, worker, ProjectUnits.Percent(100));
            Assert.NotEqual(original.Uid, newer.Uid);
            Assert.NotEqual(resource.Uid, worker.Uid);
            Assert.NotEqual(calendar.Uid, week.Uid);
            Assert.NotEqual(assignment.Uid, allocation.Uid);
            incoming.Tasks[0].Priority = 300;
            foreach (var pair in new[] { (copy, incoming), (incoming, copy) }) {
                var error = Assert.Throws<ProjectMergeConflictException>(() => pair.Item1.Merge(ancestor, pair.Item2));
                Assert.Contains(error.Conflicts, c => c.Kind == ProjectMergeConflictKind.DeleteModify && c.Path.EndsWith("/Priority", StringComparison.Ordinal));
            }
        }
    }

    private static ProjectDocument Create(bool reverse = false) {
        var document = ProjectDocument.Create();
        document.Calendar = document.Calendars.AddStandardWorkingWeek();
        var first = document.Tasks.Add("Survey");
        document.Tasks.Add("Survey");
        var resource = document.Resources.AddWork("Reviewer");
        document.Assignments.Add(first, resource, ProjectUnits.Percent(100));
        var field = document.CustomFields.Add();
        field.FieldId = "188743731";
        field.FieldName = "Text1";
        document.SetCustomFieldValue(first, field, "West");
        foreach (int slot in reverse ? new[] { 2, 0 } : new[] { 0, 2 }) {
            var baseline = first.Baselines.Add();
            baseline.Number = slot;
            baseline.Cost = 500 + slot;
        }
        return document;
    }

    [Fact]
    public void ComparesBySlotAndUidAndCombinesIndependentEditsOnADetachedCopy() {
        using var ancestor = Create();
        using var local = Create(true);
        using var incoming = Create();
        Assert.Empty(ancestor.Compare(local));
        local.Tasks[0].Name = "Survey west";
        local.Resources[0].StandardRate = 95;
        incoming.Tasks[1].Name = "Survey east";
        incoming.Tasks[0].Baselines[1].Cost = 610;
        incoming.Assignments[0].Units = ProjectUnits.Percent(50);
        incoming.SetCustomFieldValue(incoming.Tasks[0], incoming.CustomFields[0], "East");
        var changes = ancestor.Compare(incoming);
        Assert.Equal(4, changes.Count);
        Assert.Equal(changes.Select(c => c.Path).OrderBy(p => p, StringComparer.Ordinal), changes.Select(c => c.Path));
        var cost = changes.Single(c => c.Path.EndsWith("/Baseline[Number=2]/Cost", StringComparison.Ordinal));
        Assert.Equal(502m, cost.Before);
        Assert.Equal(610m, cost.After);
        using var merged = local.Merge(ancestor, incoming);
        Assert.Equal("Survey west", merged.Tasks[0].Name);
        Assert.Equal("Survey east", merged.Tasks[1].Name);
        Assert.Equal(610m, merged.Tasks[0].Baselines.Single(b => b.Number == 2).Cost);
        Assert.Equal(95, merged.Resources[0].StandardRate);
        Assert.Equal(ProjectUnits.Percent(50), merged.Assignments[0].Units);
        Assert.Equal("East", merged.Tasks[0].CustomFields[0].Value);
        Assert.Equal("West", local.Tasks[0].CustomFields[0].Value);
        Assert.Equal("Survey", incoming.Tasks[0].Name);
    }

    [Fact]
    public void ReportsEveryDivergenceAndDoesNotApplyAnIndependentEditOnFailure() {
        using var ancestor = Create();
        using var local = Create();
        using var incoming = Create();
        void Edit(ProjectDocument project, string suffix, int value) {
            project.Tasks[0].Name += suffix;
            project.Resources[0].StandardRate = value;
            project.Assignments[0].Units = ProjectUnits.Percent(value);
            project.Calendar!.Name += suffix;
            project.Tasks[0].Baselines[0].Cost = value;
            project.SetCustomFieldValue(project.Tasks[0], project.CustomFields[0], suffix);
        }
        Edit(local, "A", 50);
        Edit(incoming, "B", 75);
        incoming.Properties.Title = "Independent";
        var error = Assert.Throws<ProjectMergeConflictException>(() => local.Merge(ancestor, incoming));
        Assert.Equal(6, error.Conflicts.Count);
        Assert.All(error.Conflicts, c => Assert.Equal(ProjectMergeConflictKind.DivergentValue, c.Kind));
        var name = error.Conflicts.Single(c => c.Path.StartsWith("/Task[", StringComparison.Ordinal) && c.Path.EndsWith("/Name", StringComparison.Ordinal));
        Assert.Equal("Survey", name.Ancestor);
        Assert.Equal("SurveyA", name.Local);
        Assert.Equal("SurveyB", name.Incoming);
        Assert.Null(local.Properties.Title);
    }

    [Fact]
    public void RejectsDeletionVersusModificationInEitherDirectionAndConflictingGuids() {
        using var ancestor = Create();
        using var local = Create();
        using var incoming = Create();
        local.Tasks.Remove(local.Tasks[1]);
        incoming.Tasks[1].Name = "East";
        foreach (var pair in new[] { (local, incoming), (incoming, local) }) {
            var error = Assert.Throws<ProjectMergeConflictException>(() => pair.Item1.Merge(ancestor, pair.Item2));
            Assert.Contains(error.Conflicts, c => c.Kind == ProjectMergeConflictKind.DeleteModify && c.Path.EndsWith("/Name", StringComparison.Ordinal));
        }
        incoming.Tasks[0].Guid = Guid.NewGuid();
        var identity = Assert.Throws<ProjectMergeConflictException>(() => ancestor.Merge(ancestor, incoming));
        Assert.Contains(identity.Conflicts, c => c.Kind == ProjectMergeConflictKind.Identity);
    }

    [Fact]
    public void RejectsExternalRelationshipsAndHonorsCancellation() {
        using var ancestor = Create();
        using var incoming = Create();
        var link = incoming.Dependencies.Add(incoming.Tasks[0], incoming.Tasks[1]);
        link.CrossProject = true;
        link.CrossProjectName = "Remote.mpp";
        var failure = Assert.Throws<ProjectMergeConflictException>(() => ancestor.Merge(ancestor, incoming));
        Assert.Contains(failure.Conflicts, c => c.Kind == ProjectMergeConflictKind.ExternalReference);
        Assert.ThrowsAny<OperationCanceledException>(() => ancestor.Compare(incoming, new CancellationToken(true)));
    }

    [Fact]
    public void ChangesNameTheirTargetEntityAndProperty() {
        using var before = ProjectDocument.Create();
        var task = before.Tasks.Add("Draft");
        before.AddTaskTextLookup(1).LookupTable!.AddTextValue("Open");
        using var after = before.Clone();
        after.Tasks[0].Cost = 25m;
        after.LookupTables[0].Alias = "Status";
        var changes = before.Compare(after);
        var cost = Assert.Single(changes, c => c.Target == ProjectChangeTarget.Task);
        Assert.Equal((task.Uid, "Cost", (object?)null, (object?)25m), (cost.EntityUid, cost.PropertyName, cost.Before, cost.After));
        var alias = Assert.Single(changes, c => c.Target == ProjectChangeTarget.LookupTable);
        Assert.Equal((null, "Alias"), (alias.EntityUid, alias.PropertyName));
    }
}
