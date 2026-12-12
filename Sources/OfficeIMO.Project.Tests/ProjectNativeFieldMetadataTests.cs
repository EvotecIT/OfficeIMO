using OfficeIMO.Core.Internal;

namespace OfficeIMO.Project.Tests;

public sealed class ProjectNativeFieldMetadataTests {
    [Fact]
    public void StrictCreationPreservesInterleavedListsAndRejectsReversedIdsWithinOneList() {
        using var project = ProjectDocument.Create().StartsOn(new DateTime(2026, 10, 5, 8, 0, 0)).StandardWorkingWeek();
        var first = project.AddTaskTextLookup(1).GetLookupTable()!;
        var second = project.AddTaskTextLookup(2).GetLookupTable()!;
        first.AddTextValue("Accepted");
        second.AddTextValue("Active");
        first.AddTextValue("Waiting");
        var options = new ProjectSaveOptions { Format = ProjectFileFormat.Mpp14 };
        using var copy = project.Clone(options);
        var saved = copy.CustomFields.Single(f => f.FieldName == "Text1").GetLookupTable()!;
        Assert.Equal(new[] { "Accepted", "Waiting" }, saved.Values.Select(v => v.Value));
        Assert.Equal(new int?[] { 1, 3 }, saved.Values.Select(v => v.ValueId));
        first.Values[0].ValueId = 3;
        first.Values[1].ValueId = 1;
        using var output = new MemoryStream();
        Assert.ThrowsAny<InvalidOperationException>(() => project.Save(output, options));
        Assert.Equal(0, output.Length);
    }

    [Fact]
    public void ContradictoryLookupOwnerDoesNotAttachAChoiceToAnotherField() {
        string path = ProjectNativeTests.Fixture("Formulas.mpp", "Project2024Formulas");
        var original = File.ReadAllBytes(path);
        Assert.True(OfficeCompoundFileReader.TryRead(original, out OfficeCompoundFile? file, out var error), error);
        const string stream = "   114/TBkndTask/Props";
        var data = (byte[])file!.Streams[stream].Clone();
        using var native = ProjectDocument.Load(path);
        var field = native.CustomFields.Single(f => f.FieldName == "Text2");
        var guid = Guid.Parse(field.LookupTableGuid!).ToByteArray();
        int owner = Enumerable.Range(36, data.Length - guid.Length - 35)
            .Single(i => data[i] == guid[0] && data.Skip(i).Take(guid.Length).SequenceEqual(guid));
        Assert.Equal(188743734, BitConverter.ToInt32(data, owner - 36));
        BitConverter.GetBytes(188743731).CopyTo(data, owner - 36);
        byte[] source = OfficeCompoundFileWriter.Rewrite(file, new Dictionary<string, byte[]> { [stream] = data });
        using var copy = ProjectDocument.Load(new MemoryStream(source));
        Assert.Empty(copy.OutlineCodes);
        Assert.DoesNotContain(copy.Tasks.GetByUid(1).CustomFields, v => v.FieldId == field.FieldId);
        Assert.Contains(copy.ReadDiagnostics, d => d.Code == "PROJECT_NATIVE_LOOKUP_OPAQUE");
        using var preserved = new MemoryStream();
        copy.Save(preserved);
        Assert.Equal(source, preserved.ToArray());
    }

    [Fact]
    public void DesktopXmlSelectionsResolveNumericIdsFromTheReferencedLookupTable() {
        using var xml = ProjectDocument.Load(ProjectNativeTests.Fixture("Choices.xml", "Project2024Formulas"));
        var options = new ProjectSaveOptions { Format = ProjectFileFormat.Mpp14 };
        var report = xml.AssessSave(options);
        Assert.Contains(report.Diagnostics, d => d.Code == "PROJECT_XML_EXTENSION_LOSS");
        Assert.DoesNotContain(report.Diagnostics, d => d.Code == "PROJECT_NATIVE_FIELD_LOSS" &&
            (d.Location!.StartsWith("/Definition", StringComparison.Ordinal) || d.Location.Contains("/Custom[")));
        options.LossPolicy = OfficeLossPolicy.Report;
        using var native = xml.Clone(options);
        var task = native.Tasks.GetByUid(1);
        Assert.Equal(30, task.CustomFields.Count);
        foreach (var original in xml.Tasks.GetByUid(1).CustomFields) {
            var field = xml.CustomFields.Single(f => f.FieldId == original.FieldId);
            var expected = field.GetLookupTable()!.Values.Single(v => v.Guid == original.ValueGuid);
            var stored = task.CustomFields.Single(v => v.FieldId == field.FieldId);
            Assert.Equal(field.Guid, native.CustomFields.Single(f => f.FieldId == field.FieldId).Guid);
            Assert.Equal(expected.ValueId.ToString(), stored.ValueId);
            Assert.Equal((expected.Guid, expected.Value), (stored.ValueGuid, stored.Value));
        }
    }

    [Fact]
    public void AppendingToNonAdjacentListsPreservesOtherRowsAndSelections() {
        using var native = ProjectDocument.Load(ProjectNativeTests.Fixture("Choices.mpp", "Project2024Formulas"));
        var task = native.Tasks.GetByUid(1);
        foreach (var field in native.CustomFields.Where(f => f.FieldName is "Text7" or "Text25")) {
            var entry = field.GetLookupTable()!.AddTextValue("Sent " + field.FieldName, "Approved");
            native.SetCustomFieldLookupValue(task, field, entry);
        }
        using var copy = native.Clone();
        var values = copy.Tasks.GetByUid(1).CustomFields;
        Assert.Equal(62, copy.OutlineCodes.Sum(t => t.Values.Count));
        foreach (var field in native.CustomFields) {
            var original = field.GetLookupTable()!.Values;
            var saved = copy.CustomFields.Single(f => f.FieldId == field.FieldId).GetLookupTable()!.Values;
            Assert.Equal(original.Select(v => (v.ValueId, v.Guid, v.Value, v.Description)),
                saved.Select(v => (v.ValueId, v.Guid, v.Value, v.Description)));
            Assert.Equal(original.Last().Guid, values.Single(v => v.FieldId == field.FieldId).ValueGuid);
        }
    }

    [Theory]
    [InlineData(ProjectFileFormat.Mpp14)]
    [InlineData(ProjectFileFormat.Mpt14)]
    public void CreatingTextTablesInReverseOrderPreservesEachFieldsOwnChoices(ProjectFileFormat format) {
        using var project = ProjectDocument.Create().StartsOn(new DateTime(2026, 10, 5, 8, 0, 0)).StandardWorkingWeek();
        var task = project.Tasks.Add("Prepare");
        task.Duration = ProjectDuration.WorkingDays(1);
        for (int i = 30; i > 0; i--) {
            var field = project.AddTaskTextLookup(i, "State " + i);
            var table = field.GetLookupTable()!;
            var accepted = table.AddTextValue("Accepted " + i, "Work can begin");
            table.AddTextValue("Waiting " + i, "Needs review");
            project.SetCustomFieldLookupValue(task, field, accepted);
        }
        project.Recalculate(new ProjectScheduleOptions { CalculateAssignments = true });
        using var copy = project.Clone(new ProjectSaveOptions { Format = format });
        Assert.Equal(30, copy.OutlineCodes.Count);
        Assert.Equal(60, copy.OutlineCodes.SelectMany(t => t.Values).Select(v => v.ValueId).Distinct().Count());
        foreach (var expected in project.CustomFields) {
            var field = copy.CustomFields.Single(f => f.FieldId == expected.FieldId);
            Assert.Equal((expected.FieldName, expected.Alias, expected.LookupTableGuid),
                (field.FieldName, field.Alias, field.LookupTableGuid));
            var choices = expected.GetLookupTable()!.Values;
            Assert.Equal(choices.Select(v => (v.ValueId, v.Guid, v.Value, v.Description)),
                field.GetLookupTable()!.Values.Select(v => (v.ValueId, v.Guid, v.Value, v.Description)));
            var stored = copy.Tasks.GetByUid(task.Uid).CustomFields.Single(v => v.FieldId == field.FieldId);
            Assert.Equal((choices[0].Guid, choices[0].Value), (stored.ValueGuid, stored.Value));
        }
    }

    [Fact]
    public void ThirtyTaskTextTablesMatchDesktopExportAndKeepSeparateSelections() {
        string path = ProjectNativeTests.Fixture("Choices.mpp", "Project2024Formulas");
        using var native = ProjectDocument.Load(path);
        using var xml = ProjectDocument.Load(ProjectNativeTests.Fixture("Choices.xml", "Project2024Formulas"));
        var task = native.Tasks.GetByUid(1);
        var expected = xml.Tasks.GetByUid(1);
        Assert.Equal(30, native.OutlineCodes.Count);
        Assert.Equal(30, task.CustomFields.Count);
        using var unchanged = new MemoryStream();
        native.Save(unchanged);
        Assert.Equal(File.ReadAllBytes(path), unchanged.ToArray());
        foreach (var selection in expected.CustomFields) {
            var field = native.CustomFields.Single(f => f.FieldId == selection.FieldId);
            var exported = xml.CustomFields.Single(f => f.FieldId == selection.FieldId);
            Assert.Equal((exported.FieldName, exported.Alias, exported.LookupTableGuid),
                (field.FieldName, field.Alias, field.LookupTableGuid));
            var table = field.GetLookupTable()!;
            Assert.Equal(exported.GetLookupTable()!.Values.Select(v => (v.ValueId, v.Guid, v.Value, v.Description)),
                table.Values.Select(v => (v.ValueId, v.Guid, v.Value, v.Description)));
            var current = task.CustomFields.Single(v => v.FieldId == field.FieldId);
            Assert.Equal((selection.Value, selection.ValueGuid), (current.Value, current.ValueGuid));
            native.SetCustomFieldLookupValue(task, field, table.Values[0]);
        }
        using var copy = native.Clone();
        var values = copy.Tasks.GetByUid(1).CustomFields;
        Assert.Equal(30, values.Count);
        foreach (var field in xml.CustomFields.Where(f => f.LookupTableGuid != null)) {
            var choice = field.GetLookupTable()!.Values[0];
            var stored = values.Single(v => v.FieldId == field.FieldId);
            Assert.Equal((choice.Value, choice.Guid), (stored.Value, stored.ValueGuid));
        }
    }

    [Fact]
    public void EmptyPlanKeepsTheLookupFieldNameWithoutAnyTaskRecords() {
        using var project = ProjectDocument.Create().StartsOn(new DateTime(2026, 10, 5, 8, 0, 0)).StandardWorkingWeek();
        var field = project.AddTaskTextLookup(1, "Status");
        field.GetLookupTable()!.AddTextValue("Open");
        using var copy = project.Clone(new ProjectSaveOptions { Format = ProjectFileFormat.Mpp14 });
        var restored = Assert.Single(copy.CustomFields);
        Assert.Equal("Text1", restored.FieldName);
        Assert.Equal("Status", restored.Alias);
        Assert.Equal("Open", Assert.Single(restored.GetLookupTable()!.Values).Value);
    }

    [Theory]
    [InlineData(1, null)]
    [InlineData(2, "State")]
    public void CreatingARestrictedTaskLookupPersistsChoicesAndSelection(int number, string? alias) {
        using var project = ProjectDocument.Create().StartsOn(new DateTime(2026, 10, 5, 8, 0, 0)).StandardWorkingWeek();
        var task = project.Tasks.Add("Prepare");
        task.Duration = ProjectDuration.WorkingDays(1);
        var field = project.AddTaskTextLookup(number, alias);
        var table = field.GetLookupTable()!;
        table.AddTextValue("Accepted", "Work can begin");
        var waiting = table.AddTextValue("Waiting", "Needs review");
        project.SetCustomFieldLookupValue(task, field, waiting);
        Assert.Throws<InvalidOperationException>(() => project.SetCustomFieldValue(task, field, "Accepted"));
        Assert.Throws<InvalidOperationException>(() => project.AddTaskTextLookup(number));
        Assert.Single(project.OutlineCodes);
        project.Recalculate(new ProjectScheduleOptions { CalculateAssignments = true });
        var options = new ProjectSaveOptions { Format = ProjectFileFormat.Mpp14 };
        using var copy = project.Clone(options);
        var restored = Assert.Single(copy.CustomFields);
        Assert.Equal("Text" + number, restored.FieldName);
        Assert.Equal(alias, restored.Alias);
        var choices = restored.GetLookupTable()!;
        Assert.Equal(table.Guid, choices.Guid);
        Assert.Equal(table.Values.Select(v => (v.ValueId, v.Guid, v.Value, v.Description)),
            choices.Values.Select(v => (v.ValueId, v.Guid, v.Value, v.Description)));
        var selection = Assert.Single(copy.Tasks.GetByUid(task.Uid).CustomFields);
        Assert.Equal(waiting.Value, selection.Value);
        Assert.Equal(waiting.Guid, selection.ValueGuid);
        table.Values[1].ParentValueId = 1;
        using var stream = new MemoryStream();
        var error = Assert.Throws<InvalidDataException>(() => project.Save(stream, options));
        Assert.Contains("PROJECT_LOOKUP_VALUE_REFERENCE", error.Message);
        Assert.Equal(0, stream.Length);
    }

    [Fact]
    public void SelectingANewChoiceDoesNotRenumberImportedTaskRows() {
        var bytes = File.ReadAllBytes(ProjectNativeTests.Fixture("Formulas.mpp", "Project2024Formulas"));
        Assert.True(OfficeCompoundFileReader.TryRead(bytes, out OfficeCompoundFile? file, out var error), error);
        const string prefix = "   114/TBkndTask/";
        var metadata = file!.Streams[prefix + "FixedMeta"];
        var data = (byte[])file.Streams[prefix + "FixedData"].Clone();
        int count = BitConverter.ToInt32(metadata, 8);
        int width = (metadata.Length - 16) / count;
        int offset = Enumerable.Range(0, count).Select(i => 16 + i * width)
            .Where(i => (BitConverter.ToUInt16(metadata, i) & 6) == 0)
            .Select(i => BitConverter.ToInt32(metadata, i + 4)).Single(i => BitConverter.ToInt32(data, i + 4) == 1);
        BitConverter.GetBytes(7).CopyTo(data, offset);
        var input = OfficeCompoundFileWriter.Rewrite(file, new Dictionary<string, byte[]> { [prefix + "FixedData"] = data });
        using var native = ProjectDocument.Load(new MemoryStream(input));
        var task = native.Tasks.GetByUid(1);
        Assert.Equal(7, task.DisplayId);
        var field = native.CustomFields.Single(f => f.FieldName == "Text2");
        var choice = field.GetLookupTable()!.AddTextValue("Review");
        native.SetCustomFieldLookupValue(task, field, choice);
        native.ApplyCustomFields(native.CalculateCustomFields());
        using var copy = native.Clone();
        Assert.Equal(7, copy.Tasks.GetByUid(1).DisplayId);
    }

    [Fact]
    public void AppendingTextChoicesKeepsOriginalRowsAndQualifiesOnlyTheLookupEdit() {
        using var native = ProjectDocument.Load(ProjectNativeTests.Fixture("Formulas.mpp", "Project2024Formulas"));
        var field = native.CustomFields.Single(f => f.FieldName == "Text2");
        var table = field.GetLookupTable()!;
        Assert.Throws<ArgumentException>(() => table.AddTextValue(" ready "));
        var review = table.AddTextValue("Review");
        var sent = table.AddTextValue("Sent", "Dostarczono – Łódź");
        Assert.Equal(3, review.ValueId);
        Assert.Equal(4, sent.ValueId);
        Assert.NotEqual(review.Guid, sent.Guid);
        var task = native.Tasks.GetByUid(1);
        native.SetCustomFieldLookupValue(task, field, sent);
        native.ApplyCustomFields(native.CalculateCustomFields());
        using var copy = native.Clone();
        var rows = Assert.Single(copy.OutlineCodes).Values;
        Assert.Equal(table.Values.Select(v => (v.ValueId, v.Guid, v.Value, v.Description)),
            rows.Select(v => (v.ValueId, v.Guid, v.Value, v.Description)));
        var selected = copy.Tasks.GetByUid(1).CustomFields.Single(f => f.FieldId == field.FieldId);
        Assert.Equal("Sent", selected.Value);
        Assert.Equal(sent.Guid, selected.ValueGuid);
        native.Tasks.Add("Unrelated structural change");
        Assert.Contains(native.AssessSave().Diagnostics, d => d.Code == "PROJECT_NATIVE_STRUCTURAL_OPAQUE");
    }

    [Fact]
    public void RenamingSelectedAndUnselectedLabelsPreservesNativeLookupIdentity() {
        using var native = ProjectDocument.Load(ProjectNativeTests.Fixture("Formulas.mpp", "Project2024Formulas"));
        var task = native.Tasks.GetByUid(1);
        var field = native.CustomFields.Single(f => f.FieldName == "Text2");
        var table = field.GetLookupTable()!;
        table.Values[0].Description = "Gotowe – Łódź";
        table.Values[1].Value = "Waiting for approval";
        table.Values[0].Value = "Approved";
        Assert.Contains(native.AssessSave().Diagnostics, d => d.Code == "PROJECT_LOOKUP_VALUE_REFERENCE");
        native.SetCustomFieldLookupValue(task, field, table.Values[0]);
        native.ApplyCustomFields(native.CalculateCustomFields());
        using var copy = native.Clone();
        var saved = Assert.Single(copy.OutlineCodes);
        Assert.Equal(table.Guid, saved.Guid);
        Assert.Equal(table.Values.Select(v => (v.ValueId, v.Guid, v.Value, v.Description)),
            saved.Values.Select(v => (v.ValueId, v.Guid, v.Value, v.Description)));
        Assert.Equal(task.CustomFields.Select(v => (v.FieldId, v.ValueGuid, v.Value)),
            copy.Tasks.GetByUid(1).CustomFields.Select(v => (v.FieldId, v.ValueGuid, v.Value)));
        saved.Values[1].Value = "approved";
        Assert.Contains(copy.AssessSave().Diagnostics, d => d.Code == "PROJECT_NATIVE_EDIT_UNSUPPORTED");
        saved.Values[1].Value = "Pending";
        saved.Values[1].ValueId = 3;
        Assert.Contains(copy.AssessSave().Diagnostics, d => d.Code == "PROJECT_NATIVE_EDIT_UNSUPPORTED");
    }

    [Fact]
    public void ClearingAndRestoringATaskSelectionRetainsSiblingFormulaValues() {
        using var native = ProjectDocument.Load(ProjectNativeTests.Fixture("Formulas.mpp", "Project2024Formulas"));
        var task = native.Tasks.GetByUid(1);
        var field = native.CustomFields.Single(f => f.FieldName == "Text2");
        var selected = task.CustomFields.Single(v => v.FieldId == field.FieldId);
        task.CustomFields.Remove(selected);
        Assert.Contains(native.AssessSave().Diagnostics, d => d.Code == "PROJECT_NATIVE_STORED_TOTALS");
        native.ApplyCustomFields(native.CalculateCustomFields());
        using var cleared = native.Clone();
        var original = task.CustomFields.Select(v => (v.FieldId, v.Value)).ToArray();
        var target = cleared.Tasks.GetByUid(1);
        Assert.Equal(original, target.CustomFields.Select(v => (v.FieldId, v.Value)));
        var definition = cleared.CustomFields.Single(f => f.FieldId == field.FieldId);
        var entry = definition.GetLookupTable()!.Values.Single(v => v.Value == "Waiting");
        cleared.SetCustomFieldLookupValue(target, definition, entry);
        cleared.ApplyCustomFields(cleared.CalculateCustomFields());
        using var restored = cleared.Clone();
        var values = restored.Tasks.GetByUid(1).CustomFields;
        Assert.Equal(original, values.Where(v => v.FieldId != field.FieldId).Select(v => (v.FieldId, v.Value)));
        var saved = values.Single(v => v.FieldId == field.FieldId);
        Assert.Equal("Waiting", saved.Value);
        Assert.Equal(entry.Guid, saved.ValueGuid);
    }
    [Fact]
    public void InactiveTasksStillReceiveLocalFormulaResults() {
        using var project = ProjectDocument.Create().StartsOn(new DateTime(2026, 10, 5, 8, 0, 0)).StandardWorkingWeek();
        project.Tasks.Add("Design").Duration = ProjectDuration.WorkingDays(1);
        var inactive = project.Tasks.Add("Dormant");
        inactive.Duration = ProjectDuration.WorkingDays(1);
        inactive.IsActive = false;
        inactive.IsCritical = false;
        var definition = project.CustomFields.Add();
        definition.FieldId = "188743731";
        definition.FieldName = "Text1";
        definition.Alias = "Label";
        definition.Formula = "UCase([Name])";
        definition.SummaryCalculation = 2;
        project.Recalculate(new ProjectScheduleOptions { CalculateAssignments = true }).Report.ThrowIfErrors();
        project.ApplyCustomFields(project.CalculateCustomFields());
        Assert.Equal("DORMANT", Assert.Single(inactive.CustomFields).Value);
        using var output = new MemoryStream();
        project.Save(output, new ProjectSaveOptions { Format = ProjectFileFormat.Mpp14 });
        output.Position = 0;
        using var reopened = ProjectDocument.Load(output);
        var saved = reopened.Tasks.GetByUid(inactive.Uid);
        Assert.False(saved.IsActive);
        Assert.Equal("DORMANT", Assert.Single(saved.CustomFields).Value);
    }

    [Fact]
    public void NewNativeFormulasRetainAliasesAndAppliedResultsAcrossOwners() {
        using var project = ProjectDocument.Create().StartsOn(new DateTime(2026, 10, 5, 8, 0, 0)).StandardWorkingWeek();
        var task = project.Tasks.Add("Design");
        task.Duration = ProjectDuration.WorkingDays(1);
        project.Resources.AddWork("Engineer");
        var fields = new[] {
            ("188743731", "Text1", "Label", "UCase([Name])", "DESIGN"),
            ("188743767", "Number1", "Points", "3*4+1", "13"),
            ("188743734", "Text2", "Display", "LCase([Name]) & \":\" & CStr([Number1])", "design:13"),
            ("188743752", "Flag1", "Approved", "[Number1]>2", "1"),
            ("205520904", "Text1", "Worker", "UCase([Name])", "ENGINEER"),
            ("205521008", "Number1", "Weight", "17+2", "19"),
            ("205521023", "Flag1", "Billable", "[Number1]>10", "1")
        };
        foreach (var (id, name, alias, formula, _) in fields) {
            var definition = project.CustomFields.Add();
            definition.FieldId = id;
            definition.FieldName = name;
            definition.Alias = alias;
            definition.Formula = formula;
            definition.SummaryCalculation = 2;
        }
        project.Recalculate(new ProjectScheduleOptions { CalculateAssignments = true }).Report.ThrowIfErrors();
        var options = new ProjectSaveOptions { Format = ProjectFileFormat.Mpp14 };
        Assert.Contains(project.AssessSave(options).Diagnostics, d => d.Code == "PROJECT_NATIVE_FORMULA_CACHE");
        project.ApplyCustomFields(project.CalculateCustomFields());
        Assert.False(project.IsScheduleStale);
        Assert.False(project.AreWorkCostTotalsStale);
        using var output = new MemoryStream();
        project.Save(output, options);
        // Project discards all task aliases if this directory follows insertion order.
        Assert.True(OfficeIMO.Core.Internal.OfficeCompoundFileReader.TryRead(output.ToArray(), out OfficeIMO.Core.Internal.OfficeCompoundFile? file, out var error), error);
        var aliases = ProjectNativeProperties.Read(file!.Streams["   114/TBkndTask/Props"], default)[0x04400001];
        Assert.Equal(new uint[] { 188743731, 188743734, 188743752, 188743767 },
            Enumerable.Range(0, aliases.Int32(8)).Select(i => aliases.UInt32(12 + 8 * i)));
        output.Position = 0;
        using var reopened = ProjectDocument.Load(output);
        var stored = reopened.Tasks.GetByUid(1).CustomFields.Concat(reopened.Resources.GetByUid(1).CustomFields);
        foreach (var (id, name, alias, formula, result) in fields) {
            var field = reopened.CustomFields.Single(d => d.FieldId == id);
            Assert.Equal((name, alias, formula, (int?)2), (field.FieldName, field.Alias, field.Formula, field.SummaryCalculation));
            Assert.Equal(result, stored.Single(v => v.FieldId == id).Value);
        }
        reopened.Tasks.GetByUid(1).Name = "Install";
        reopened.Resources.GetByUid(1).Name = "Operator";
        reopened.ApplyCustomFields(reopened.CalculateCustomFields());
        Assert.Equal("install:13", stored.Single(v => v.FieldId == "188743734").Value);
        Assert.Equal("OPERATOR", stored.Single(v => v.FieldId == "205520904").Value);
        using var renamed = new MemoryStream();
        reopened.Save(renamed);
        renamed.Position = 0;
        using var copy = ProjectDocument.Load(renamed);
        Assert.Equal("install:13", copy.Tasks.GetByUid(1).CustomFields.Single(v => v.FieldId == "188743734").Value);
        Assert.Equal("OPERATOR", copy.Resources.GetByUid(1).CustomFields.Single(v => v.FieldId == "205520904").Value);
        copy.Tasks.GetByUid(1).Duration = ProjectDuration.WorkingDays(2);
        copy.ApplyCustomFields(copy.CalculateCustomFields());
        Assert.True(copy.IsScheduleStale);
        Assert.True(copy.AreWorkCostTotalsStale);
    }

    [Fact]
    public void LocalFormulasAndLookupSelectionsMatchDesktopExport() {
        string path = ProjectNativeTests.Fixture("Formulas.mpp", "Project2024Formulas");
        using var native = ProjectDocument.Load(path);
        using var xml = ProjectDocument.Load(ProjectNativeTests.Fixture("Formulas.xml", "Project2024Formulas"));
        var formulas = xml.CustomFields.Where(f => f.Formula != null).ToArray();
        Assert.Equal(9, formulas.Length);
        foreach (var expected in formulas) {
            var field = native.CustomFields.Single(f => f.FieldId == expected.FieldId);
            Assert.Equal(expected.Formula, field.Formula);
            Assert.Equal(expected.SummaryCalculation, field.SummaryCalculation);
        }
        var task = native.Tasks.GetByUid(1);
        Assert.Throws<InvalidOperationException>(() => native.SetCustomFieldValue(task, native.CustomFields.Single(f => f.FieldName == "Text1"), "Override"));
        var definition = native.CustomFields.Single(f => f.FieldName == "Text2");
        var table = definition.GetLookupTable()!;
        Assert.Equal(xml.OutlineCodes.Single().Guid, table.Guid);
        Assert.Equal(xml.OutlineCodes.Single().Values.Select(v => (v.ValueId, v.Guid, v.Value, v.Description)),
            table.Values.Select(v => (v.ValueId, v.Guid, v.Value, v.Description)));
        var selected = task.CustomFields.Single(v => v.FieldId == definition.FieldId);
        Assert.Equal("Ready", selected.Value);
        Assert.Equal(xml.Tasks.GetByUid(1).CustomFields.Single(v => v.FieldId == definition.FieldId).ValueGuid, selected.ValueGuid);
        using var saved = new MemoryStream();
        native.Save(saved);
        Assert.Equal(File.ReadAllBytes(path), saved.ToArray());
    }

    [Fact]
    public void NativeLookupCanSwitchTwiceWithoutLosingFormulaOrTableIdentity() {
        using var input = File.OpenRead(ProjectNativeTests.Fixture("Formulas.mpp", "Project2024Formulas"));
        using var copy = new MemoryStream();
        input.CopyTo(copy);
        using var native = ProjectDocument.Load(copy);
        var task = native.Tasks.GetByUid(1);
        var definition = native.CustomFields.Single(f => f.FieldName == "Text2");
        var table = definition.GetLookupTable()!;
        foreach (var name in new[] { "Waiting", "Ready" }) {
            var target = table.Values.Single(v => v.Value == name);
            native.SetCustomFieldLookupValue(task, definition, target);
            Assert.Contains(native.AssessSave().Diagnostics, d => d.Code == "PROJECT_NATIVE_STORED_TOTALS");
            native.ApplyCustomFields(native.CalculateCustomFields());
            native.Save();
            using var restored = ProjectDocument.Load(new MemoryStream(copy.ToArray()));
            var selected = restored.Tasks.GetByUid(1).CustomFields.Single(v => v.FieldId == definition.FieldId);
            Assert.Equal(name, selected.Value);
            Assert.Equal(target.Guid, selected.ValueGuid);
            Assert.Equal(9, restored.CustomFields.Count(f => f.Formula != null));
        }
    }

    [Fact]
    public void RenameRequiresCurrentFormulaResultsAndWritesTheAppliedText() {
        using var native = ProjectDocument.Load(ProjectNativeTests.Fixture("Formulas.mpp", "Project2024Formulas"));
        var task = native.Tasks.GetByUid(1);
        task.Name = "Build";
        using var saved = new MemoryStream();
        Assert.Contains(native.AssessSave().Diagnostics, d => d.Code == "PROJECT_NATIVE_FORMULA_CACHE");
        Assert.ThrowsAny<InvalidOperationException>(() => native.Save(saved));
        Assert.Equal(0, saved.Length);
        native.ApplyCustomFields(native.CalculateCustomFields());
        task.Name = "Install";
        Assert.Throws<InvalidDataException>(() => native.Save(saved));
        native.ApplyCustomFields(native.CalculateCustomFields());
        native.Save(saved);
        using var copy = ProjectDocument.Load(new MemoryStream(saved.ToArray()));
        Assert.Equal("Install", copy.Tasks.GetByUid(1).Name);
        Assert.Equal("INSTALL:26", copy.Tasks.GetByUid(1).CustomFields.Single(v => v.FieldId == "188743731").Value);
        Assert.Equal("Ready", copy.Tasks.GetByUid(1).CustomFields.Single(v => v.FieldId == "188743734").Value);
    }

    [Fact]
    public void FormulaGrowthPreservesLaterRulesAndCalculatesTheDesktopResult() {
        using var native = ProjectDocument.Load(ProjectNativeTests.Fixture("Formulas.mpp", "Project2024Formulas"));
        var number = native.CustomFields.Single(f => f.FieldId == "188743767");
        var text = native.CustomFields.Single(f => f.FieldId == "188743731");
        number.Formula = number.Formula!.Replace("*2", "*3+12");
        text.Formula = text.Formula!.Replace("UCase", "LCase");
        Assert.Equal(2, native.AssessSave().Diagnostics.Count(d => d.Code == "PROJECT_NATIVE_FORMULA_CACHE"));
        using var saved = new MemoryStream();
        Assert.ThrowsAny<InvalidOperationException>(() => native.Save(saved));
        Assert.Equal(0, saved.Length);
        native.Save(saved, new ProjectSaveOptions { LossPolicy = OfficeLossPolicy.Report });
        saved.Position = 0;
        using var restored = ProjectDocument.Load(saved);
        Assert.Equal(native.CustomFields.Select(f => f.Formula), restored.CustomFields.Select(f => f.Formula));
        var calculated = restored.CalculateCustomFields();
        Assert.False(calculated.Report.HasErrors);
        Assert.Equal("41", calculated.Values.Single(v => v.EntityUid == 1 && v.FieldId == number.FieldId).Value);
        Assert.Equal("design:41", calculated.Values.Single(v => v.EntityUid == 1 && v.FieldId == text.FieldId).Value);
        var task = restored.Tasks.GetByUid(1);
        Assert.Equal("Ready", task.CustomFields.Single(v => v.FieldId == "188743734").Value);
        Assert.Equal("DESIGN:26", task.CustomFields.Single(v => v.FieldId == text.FieldId).Value);
    }
}
