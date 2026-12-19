using OfficeIMO.Core.Internal;

namespace OfficeIMO.Project.Tests;

public sealed class ProjectNativeTests {
    internal static string Fixture(string name, string folder = "Project2024") => Path.Combine(AppContext.BaseDirectory, "Fixtures", folder, name);

    [Theory]
    [InlineData(ProjectFileFormat.Mpp8)]
    [InlineData(ProjectFileFormat.Mpp9)]
    [InlineData(ProjectFileFormat.Mpp12)]
    [InlineData(ProjectFileFormat.Mpp14)]
    public void TaskStartAndFinishSixThroughTenRemainDistinctAfterNativeEdits(ProjectFileFormat format) {
        using var project = ProjectNativeAuthoringTests.Create();
        var task = project.Tasks.GetByUid(2);
        for (int i = 0; i < 10; i++) {
            var field = task.CustomFields.Add();
            field.FieldId = (188743962 + i).ToString(System.Globalization.CultureInfo.InvariantCulture);
            field.Value = new DateTime(2026, 10, 5 + i, 8, i, 0).ToString("s", System.Globalization.CultureInfo.InvariantCulture);
        }
        var options = new ProjectSaveOptions { Format = format, LossPolicy = OfficeLossPolicy.Report };
        using var created = project.Clone(options);
        var values = created.Tasks.GetByUid(2).CustomFields;
        Assert.Equal(task.CustomFields.Select(f => (f.FieldId, f.Value)), values.Select(f => (f.FieldId, f.Value)));
        values.Single(f => f.FieldId == "188743971").Value = "2026-10-19T13:21:00";
        using var edited = created.Clone(options);
        Assert.Equal(values.Select(f => (f.FieldId, f.Value)),
            edited.Tasks.GetByUid(2).CustomFields.Select(f => (f.FieldId, f.Value)));
    }
    [Fact]
    public void SharedSaveOptionsKeepStrictDefaultsAndRejectUnsupportedSettingsBeforeWriting() {
        using var project = ProjectDocument.Load(Fixture("delivery.mpp"));
        var options = new ProjectSaveOptions();
        Assert.Equal(OfficeLossPolicy.Fail, options.LossPolicy);
        Assert.Equal(128L * 1024 * 1024, options.MaxOutputBytes);
        var copy = options.Clone();
        copy.LossPolicy = OfficeLossPolicy.Report;
        copy.Culture = System.Globalization.CultureInfo.InvariantCulture;
        using var destination = new MemoryStream();
        Assert.Throws<ArgumentException>(() => project.Save(destination, copy));
        copy.Culture = null;
        copy.Progress = new Progress<OfficeProgress>();
        Assert.Throws<ArgumentException>(() => project.AssessSave(copy));
        copy.Progress = null;
        copy.LossPolicy = (OfficeLossPolicy)999;
        Assert.Throws<ArgumentOutOfRangeException>(() => project.Save(destination, copy));
        Assert.Empty(destination.ToArray());
        project.Save(destination, options);
        Assert.Equal(ProjectFileFormat.Auto, options.Format);
        Assert.Equal(OfficeLossPolicy.Fail, options.LossPolicy);
        Assert.Equal(File.ReadAllBytes(Fixture("delivery.mpp")), destination.ToArray());
    }
    [Fact]
    public void SharedScheduleReportPreservesNativeWarningAndErrorSeverity() {
        using var document = ProjectDocument.Load(Fixture("delivery.mpp"));

        var dates = document.CalculateSchedule();
        Assert.False(dates.Report.HasErrors);
        var projection = Assert.Single(dates.Report.Diagnostics, finding => finding.Code == "PROJECT_NATIVE_SCHEDULE_PROJECTION");
        Assert.Equal(OfficeDiagnosticSeverity.Warning, projection.Severity);
        Assert.Equal(OfficeConversionLossKind.None, projection.LossKind);

        var assignments = document.CalculateSchedule(new ProjectScheduleOptions { CalculateAssignments = true });
        Assert.True(assignments.Report.HasErrors);
        var unsupported = Assert.Single(assignments.Report.Diagnostics, finding => finding.Code == "PROJECT_NATIVE_ASSIGNMENT_PROFILE");
        Assert.Equal(OfficeDiagnosticSeverity.Error, unsupported.Severity);
        Assert.Equal(OfficeConversionLossKind.Failure, unsupported.LossKind);
    }

    [Theory]
    [InlineData("empty")]
    [InlineData("delivery")]
    [InlineData("relationships")]
    [InlineData("calendars")]
    [InlineData("resources")]
    [InlineData("actuals")]
    [InlineData("custom-fields")]
    [InlineData("constraints", "Project2024Semantics")]
    [InlineData("backward", "Project2024Semantics")]
    [InlineData("work-cost", "Project2024Semantics")]
    [InlineData("rich-fields", "Project2024Semantics")]
    [InlineData("working-weeks", "Project2024WorkWeeks")]
    public void NativeReadAndCloneRetainWholeSourceAndTaskIdentities(string name, string folder = "Project2024") {
        var bytes = File.ReadAllBytes(Fixture(name + ".mpp", folder));
        using var native = ProjectDocument.Load(new MemoryStream(bytes));
        using var xml = ProjectDocument.Load(Fixture(name + ".xml", folder));
        Assert.Equal("MPP14", native.NativeInfo!.Generation);
        Assert.Equal(xml.Properties.Title, native.Properties.Title); Assert.Equal("OfficeIMO", native.Properties.Author);
        Assert.Equal("OfficeIMO", native.Properties.Company); Assert.Equal("OfficeIMO", native.Properties.Manager);
        Assert.False(native.IsModified);
        Assert.Equal(xml.AllTasks.Select(t => t.Uid), native.AllTasks.Select(t => t.Uid));
        foreach (var expected in xml.AllTasks) {
            var actual = native.Tasks.GetByUid(expected.Uid);
            Assert.Equal(expected.Name, actual.Name); Assert.Equal(expected.Parent?.Uid, actual.Parent?.Uid);
            Assert.Equal(expected.Start, actual.Start); Assert.Equal(expected.Finish, actual.Finish);
            Assert.Equal(expected.IsMilestone, actual.IsMilestone); Assert.Equal(expected.IsManual, actual.IsManual);
        }
        using var clone = native.Clone(); using var output = new MemoryStream(); clone.Save(output);
        Assert.Equal(bytes, output.ToArray());
        using var saved = new MemoryStream(); native.Save(saved); Assert.Equal(bytes, saved.ToArray());
    }
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void NativeNotesRejectEmbeddedNullBeforeWriting(bool allowLoss) {
        using var document = ProjectDocument.Load(Fixture("delivery.mpp"));
        document.Tasks.GetByUid(3).Notes = "Invalid\0note";
        using var target = new MemoryStream(new byte[16], true);
        Assert.Throws<InvalidDataException>(() => document.Save(target, new ProjectSaveOptions { LossPolicy = allowLoss ? OfficeLossPolicy.Report : OfficeLossPolicy.Fail }));
        Assert.Equal(new byte[16], target.ToArray());
        Assert.Throws<InvalidDataException>(() => document.Clone(new ProjectSaveOptions { LossPolicy = allowLoss ? OfficeLossPolicy.Report : OfficeLossPolicy.Fail }));
        Assert.Throws<InvalidDataException>(() => document.ToXml());
    }
    [Fact]
    public void NativeInputAndOutputBudgetsAndCancellationAreEnforced() {
        var path = Fixture("delivery.mpp");
        Assert.Equal("MaxInputBytes", Assert.Throws<OfficeLimitExceededException>(() => ProjectDocument.Load(path, new ProjectLoadOptions { MaxInputBytes = 128 })).LimitName);
        Assert.Equal(nameof(ProjectLoadOptions.MaxTasks), Assert.Throws<OfficeLimitExceededException>(() => ProjectDocument.Load(path, new ProjectLoadOptions { MaxTasks = 2 })).LimitName);
        Assert.Equal(nameof(ProjectLoadOptions.MaxEntities), Assert.Throws<OfficeLimitExceededException>(() => ProjectDocument.Load(path, new ProjectLoadOptions { MaxEntities = 4 })).LimitName);
        foreach (string limit in new[] { nameof(ProjectLoadOptions.MaxCompoundEntries), nameof(ProjectLoadOptions.MaxCompoundStreams) }) {
            var options = new ProjectLoadOptions();
            typeof(ProjectLoadOptions).GetProperty(limit)!.SetValue(options, 3);
            using var input = File.OpenRead(path);
            foreach (Action read in new Action[] { () => ProjectDocument.Load(path, options), () => ProjectNativeInfo.Read(input, options) })
                Assert.Equal(limit, Assert.Throws<OfficeLimitExceededException>(read).LimitName);
        }
        Assert.Throws<OperationCanceledException>(() => ProjectDocument.Load(path, cancellationToken: new CancellationToken(true)));
        using var document = ProjectDocument.Load(path, new ProjectLoadOptions { MaxDiagnostics = 1 });
        Assert.True(document.ReadDiagnostics.Count <= 2);
        Assert.Contains(document.ReadDiagnostics, d => d.Code == "PROJECT_DIAGNOSTICS_TRUNCATED");
        using var destination = new MemoryStream();
        Assert.Equal("MaxOutputBytes", Assert.Throws<OfficeLimitExceededException>(() => document.Save(destination, new ProjectSaveOptions { MaxOutputBytes = 128 })).LimitName);
        Assert.Equal("MaxOutputBytes", Assert.Throws<OfficeLimitExceededException>(() => document.Clone(new ProjectSaveOptions { MaxOutputBytes = 128 })).LimitName);
        Assert.Equal(0, destination.Length);
    }
    [Theory]
    [InlineData("Plan.mpp")]
    [InlineData("Slots12.mpp")]
    public void BaselineFixedCostsRemainIndependentFromCurrentCostAcrossAllSlots(string file) {
        using var document = ProjectDocument.Load(Fixture(file, "Project2024BaselineCost"));
        var task = document.Tasks.GetByUid(2);
        Assert.Equal(789m, task.FixedCost);
        Assert.Equal(11, task.Baselines.Count);
        foreach (var baseline in task.Baselines) {
            Assert.Equal(123m + baseline.Number, baseline.FixedCost);
            Assert.Equal(1123m + baseline.Number, baseline.Cost);
            baseline.FixedCost += 0.25m;
            baseline.Cost += 0.25m;
        }
        using var output = new MemoryStream();
        document.Save(output, new ProjectSaveOptions { LossPolicy = OfficeLossPolicy.Report });
        output.Position = 0;
        using var saved = ProjectDocument.Load(output);
        var updated = saved.Tasks.GetByUid(2);
        Assert.Equal(789m, updated.FixedCost);
        Assert.Equal(11, updated.Baselines.Count);
        foreach (var baseline in updated.Baselines) {
            Assert.Equal(123.25m + baseline.Number, baseline.FixedCost);
            Assert.Equal(1123.25m + baseline.Number, baseline.Cost);
        }
        Assert.All(saved.Tasks.GetByUid(3).Baselines, b => Assert.Equal(456m, b.FixedCost));
    }

    [Theory]
    [InlineData("Plan.mpp")]
    [InlineData("Slots12.mpp")]
    public void PairedBaselineEditsRequireMatchingTotalsAndRetainEveryDatedCost(string file) {
        using var document = ProjectDocument.Load(Fixture(file, "Project2024BaselineCost"));
        var task = document.Tasks.GetByUid(2);
        foreach (var baseline in task.Baselines) {
            baseline.FixedCost += 0.25m;
            baseline.Cost += 0.25m;
        }
        var options = new ProjectSaveOptions { LossPolicy = OfficeLossPolicy.Report };
        var first = task.TimephasedData.Single(t => t.Type == ProjectTimephasedType.TaskBaselineCost);
        first.Value = "112326";
        Assert.Contains(document.AssessSave(options).Diagnostics, d => d.Code == "PROJECT_NATIVE_EDIT_UNSUPPORTED");
        for (int i = 0; i <= 10; i++) {
            int type = i == 0 ? 10 : 19 + (i - 1) * 6;
            task.TimephasedData.Single(t => t.Type == (ProjectTimephasedType)type).Value = (112325 + 100 * i).ToString(System.Globalization.CultureInfo.InvariantCulture);
        }
        var slot = task.Baselines.Single(b => b.Number == 0);
        var originalFinish = slot.Finish;
        slot.Finish = originalFinish!.Value.AddDays(1);
        Assert.Contains(document.AssessSave(options).Diagnostics, d => d.Code == "PROJECT_NATIVE_EDIT_UNSUPPORTED");
        slot.Finish = originalFinish;
        using var output = new MemoryStream();
        var report = document.AssessSave(options);
        document.Save(output, options);
        Assert.Contains(report.Diagnostics, d => d.Code == "PROJECT_NATIVE_STORED_TOTALS");
        output.Position = 0;
        using var saved = ProjectDocument.Load(output);
        var updated = saved.Tasks.GetByUid(2);
        Assert.Equal(22, updated.TimephasedData.Count);
        static string? Normalized(ProjectTimephasedValue t) => t.Value?.StartsWith("PT", StringComparison.Ordinal) == true
            ? t.Value : decimal.Parse(t.Value!, System.Globalization.CultureInfo.InvariantCulture).ToString("G29", System.Globalization.CultureInfo.InvariantCulture);
        Assert.Equal(task.TimephasedData.Select(t => (t.Type, t.Start, t.Finish, Normalized(t))),
            updated.TimephasedData.Select(t => (t.Type, t.Start, t.Finish, Normalized(t))));
        Assert.All(updated.Baselines, b => Assert.Equal(1123.25m + b.Number, b.Cost));
    }

    [Fact]
    public void AllBaselineSlotsAndScalarCustomFieldsReadFromProducerRecords() {
        using var native = ProjectDocument.Load(Fixture("rich-fields.mpp", "Project2024Semantics"));
        using var xml = ProjectDocument.Load(Fixture("rich-fields.xml", "Project2024Semantics"));
        var task = native.Tasks.GetByUid(3); var expected = xml.Tasks.GetByUid(3);
        Assert.Equal(11, task.Baselines.Count);
        foreach (var baseline in expected.Baselines) {
            var actual = task.Baselines.Single(b => b.Number == baseline.Number);
            Assert.Equal(baseline.Start, actual.Start); Assert.Equal(baseline.Finish, actual.Finish);
            Assert.Equal(baseline.Work, actual.Work); Assert.Equal(baseline.Cost, actual.Cost);
            Assert.Equal(baseline.Duration?.Value, actual.Duration?.Value);
            Assert.Equal(baseline.Duration?.Unit, actual.Duration?.Unit);
            Assert.Equal(baseline.Duration?.IsElapsed, actual.Duration?.IsElapsed);
        }
        foreach (var field in task.CustomFields) {
            var reference = expected.CustomFields.Single(f => f.FieldId == field.FieldId);
            Assert.Equal(reference.Value, field.Value); Assert.Equal(reference.DurationFormat, field.DurationFormat);
        }
        Assert.Equal("Work package", native.CustomFields.Single(f => f.FieldId == "188743734").Alias);
        Assert.Equal("Native custom text", task.CustomFields.Single(f => f.FieldId == "188743734").Value);
        Assert.Equal("12345", task.CustomFields.Single(f => f.FieldId == "188743786").Value);
        Assert.Equal("1", task.CustomFields.Single(f => f.FieldId == "188743752").Value);
        Assert.Equal("1", task.CustomFields.Single(f => f.FieldId == "188743981").Value);
        Assert.Equal("1", native.Resources.GetByUid(1).CustomFields.Single(f => f.FieldId == "205521023").Value);
        Assert.Equal(11, native.Resources.GetByUid(1).Baselines.Count);
        Assert.Equal(11, native.Assignments.GetByUid(4).Baselines.Count);
    }
    [Fact]
    public void NativeCalendarExceptionsAndWorkWeeksRemainDistinctAndCalculate() {
        using var native = ProjectDocument.Load(Fixture("working-weeks.mpp", "Project2024WorkWeeks"));
        using var xml = ProjectDocument.Load(Fixture("working-weeks.xml", "Project2024WorkWeeks"));
        var calendar = native.Calendars.Single(c => c.Name == "Workshop");
        Assert.Equal(new[] { "Maintenance", "Shutdown" }, calendar.Exceptions.Select(e => e.Name));
        Assert.Single(calendar.WorkWeeks); Assert.Equal("Four-day week", calendar.WorkWeeks[0].Name);
        var schedule = native.CalculateSchedule(); schedule.Report.ThrowIfErrors();
        foreach (var task in schedule.Tasks) {
            var expected = xml.Tasks.GetByUid(task.TaskUid); Assert.Equal(expected.Start, task.Start); Assert.Equal(expected.Finish, task.Finish);
        }
    }
    [Theory]
    [InlineData("   114/TBkndTask/FixedMeta", 8, int.MaxValue)]
    [InlineData("   114/TBkndTask/Fixed2Meta", 8, 0)]
    [InlineData("   114/TBkndTask/VarMeta", 28, int.MaxValue)]
    [InlineData("   114/Props", 12, int.MaxValue)]
    public void MalformedProducerTablesFailBeforeReturningAPartialDocument(string stream, int offset, int value) {
        var bytes = Rewrite(stream, data => Buffer.BlockCopy(BitConverter.GetBytes(value), 0, data, offset, 4));
        Assert.Equal(OfficeLimitOwners.Project, Assert.Throws<OfficeInvalidFileException>(() => ProjectDocument.Load(new MemoryStream(bytes))).Owner);
    }
    [Fact]
    public void MetadataUsesUnsignedUtf8CodePagesAndUnpaddedDictionaryNames() {
        using var project = ProjectDocument.Load(Fixture("delivery.mpp"));
        Assert.Equal("OfficeIMO", project.Properties.Author);
        var bytes = File.ReadAllBytes(Fixture("delivery.mpp"));
        Assert.True(OfficeCompoundFileReader.TryRead(bytes, out OfficeCompoundFile? file, out var error), error);
        var sections = OfficeOlePropertySetReader.ReadSections(file!.Streams[OfficeOlePropertySetWriter.DocumentSummaryInformationStreamName]);
        var custom = sections.Single(s => s.Dictionary.Count != 0);
        Assert.Contains("Scheduled Start", custom.Dictionary.Values);
        Assert.Contains(custom.Properties.Values, p => p.AsString()?.Contains("zł") == true);
    }
    [Fact]
    public void NestedClassIdentitySurvivesAStreamRewriteWithoutActivatingTheObject() {
        const string storage = "ObjectPool/Item";
        const string payload = storage + "/Contents";
        var id = new Guid("1ED69B05-09A1-4512-82DF-7B7B7B1FB123");
        Assert.True(OfficeCompoundFileReader.TryRead(File.ReadAllBytes(Fixture("delivery.mpp")), out OfficeCompoundFile? file, out var error), error);
        var entries = file!.Entries.Concat(new[] { new OfficeCompoundFileEntry("Item", storage, 1, 0, classId: id) }).ToArray();
        var container = new OfficeCompoundFile(file.Streams, entries, file.RootEntry);
        byte[] data = { 7, 8, 9 };
        using var input = new MemoryStream(OfficeCompoundFileWriter.Rewrite(container, new Dictionary<string, byte[]> { [payload] = data }));
        var inventory = ProjectNativeInfo.Read(input);
        Assert.True(inventory.HasEmbeddedContent);
        Assert.Equal(id, inventory.StorageClassIds[storage]);
        using var document = ProjectDocument.Load(input);
        Assert.Equal(id, document.NativeInfo!.StorageClassIds[storage]);
        document.Tasks.GetByUid(2).Name = "Longer replacement name";
        using var output = new MemoryStream();
        document.Save(output);
        Assert.Equal(id, ProjectNativeInfo.Read(output).StorageClassIds[storage]);
        Assert.True(OfficeCompoundFileReader.TryRead(output.ToArray(), out OfficeCompoundFile? copy, out error), error);
        Assert.Equal(data, copy!.Streams[payload]);
    }

    [Fact]
    public void MacroInventoryReadsOnlyBoundedDirectoryDeclarationsAndPreservesOpaqueBytes() {
        var project = OfficeVbaProject.Create("Planning");
        project.AddModule("ScheduleNotes", "'inert");
        Assert.True(OfficeCompoundFileReader.TryRead(project.Write().ToBytes(), out OfficeCompoundFile? vba, out var error), error);
        Assert.True(OfficeCompoundFileReader.TryRead(File.ReadAllBytes(Fixture("delivery.mpp")), out OfficeCompoundFile? file, out error), error);
        var streams = new Dictionary<string, byte[]> {
            ["Macros/VBA/dir"] = vba!.Streams["VBA/dir"],
            ["Macros/VBA/ScheduleNotes"] = new byte[] { 0xff },
            ["ObjectPool/Item/VBA/dir"] = new byte[] { 2, 1 },
            ["Attachments/Huge/VBA/dir"] = new byte[512 * 1024 + 1]
        };
        var bytes = OfficeCompoundFileWriter.Rewrite(file!, streams);
        using var source = new MemoryStream(bytes, writable: false);
        var inventory = ProjectNativeInfo.Read(source);
        using var document = ProjectDocument.Load(source);
        foreach (var info in new[] { inventory, document.NativeInfo! }) {
            Assert.True(info.HasMacroStorage);
            Assert.Equal(3, info.MacroProjects.Count);
            var readable = Assert.Single(info.MacroProjects, x => x.Limitation == null);
            Assert.Equal("Macros/VBA/dir", readable.DirectoryPath);
            Assert.Equal("Planning", readable.Name);
            Assert.Equal("ScheduleNotes", Assert.Single(readable.ModuleNames));
            Assert.All(info.MacroProjects.Where(x => x.Limitation != null), x => Assert.Empty(x.ModuleNames));
        }
        using var copy = new MemoryStream();
        document.Save(copy);
        Assert.Equal(bytes, copy.ToArray());

        var directories = Enumerable.Range(1, 9).ToDictionary(i => $"ObjectPool/Item{i}/VBA/dir", _ => vba!.Streams["VBA/dir"]);
        using var many = new MemoryStream(OfficeCompoundFileWriter.Rewrite(file!, directories));
        var entries = ProjectNativeInfo.Read(many).MacroProjects;
        Assert.Equal(8, entries.Count(x => x.Name == "Planning"));
        Assert.Single(entries, x => x.Limitation != null);
    }

    [Fact]
    public void NestedContentIsInertPreservedAndReportedBeforeSignedEdits() {
        Assert.True(OfficeCompoundFileReader.TryRead(File.ReadAllBytes(Fixture("delivery.mpp")), out OfficeCompoundFile? file, out var error), error);
        const string embedded = "ObjectPool/Item/VBA/Module1";
        const string signed = "Macros/Signature";
        var bytes = OfficeCompoundFileWriter.Rewrite(file!, new Dictionary<string, byte[]> {
            [embedded] = new byte[] { 1, 2, 3 },
            [signed] = new byte[] { 4, 5 }
        });
        using var source = new MemoryStream(bytes, writable: false);
        var inventory = ProjectNativeInfo.Read(source);
        Assert.True(inventory.HasEmbeddedContent && inventory.HasMacroStorage && inventory.HasSignatureStorage);
        Assert.Equal(ProjectNativeContent.Embedded | ProjectNativeContent.Macro, inventory.Streams.Single(s => s.Path == embedded).Content);
        Assert.Equal(ProjectNativeContent.Signature, inventory.Streams.Single(s => s.Path == signed).Content);
        using var document = ProjectDocument.Load(source);
        Assert.Equal(ProjectNativeEditSupport.Signed, document.Inspect().NativeEditSupport);
        using var copy = new MemoryStream();
        document.Save(copy);
        Assert.Equal(bytes, copy.ToArray());
        document.Tasks.GetByUid(2).Name = "Change";
        var assessment = document.AssessSave(new ProjectSaveOptions { Format = ProjectFileFormat.Mpp14 });
        Assert.Contains(assessment.Diagnostics, d => d.Code == "PROJECT_NATIVE_SIGNATURE_INVALIDATED");
        using var target = new MemoryStream();
        Assert.Throws<OfficeConversionException>(() => document.Save(target));
        Assert.Equal(0, target.Length);
    }

    [Fact]
    public void AmbiguousPresentationOffsetsLeaveTheFamilyOpaqueAndPreserveSourceBytes() {
        var bytes = File.ReadAllBytes(Fixture("delivery.mpp"));
        Assert.True(OfficeCompoundFileReader.TryRead(bytes, out OfficeCompoundFile? file, out var error), error);
        const string key = "   214/CV_iew/FixedMeta";
        var index = (byte[])file!.Streams[key].Clone();
        Array.Clear(index, 30, 4); // Second view points at the first one.
        var changed = OfficeCompoundFileWriter.Rewrite(file, new Dictionary<string, byte[]> { [key] = index });
        using var input = new MemoryStream(changed);
        var inventory = ProjectNativeInfo.Read(input);
        Assert.DoesNotContain(inventory.PresentationRecords, item => item.Kind == ProjectPresentationKind.View);
        Assert.Contains(inventory.PresentationRecords, item => item.Kind == ProjectPresentationKind.Table);
        using var document = ProjectDocument.Load(input);
        using var output = new MemoryStream();
        document.Save(output);
        Assert.Equal(changed, output.ToArray());
    }

    [Fact]
    public void ContainerInventorySkipsScheduleRowsAndKeepsInputLimitsAndOwnership() {
        using var stream = File.OpenRead(Fixture("delivery.mpp"));
        stream.Position = 13;
        var options = ProjectLoadOptions.UntrustedDefaults;
        options.MaxTasks = 1;
        var info = ProjectNativeInfo.Read(stream, options);
        Assert.Equal(13, stream.Position);
        Assert.Equal("MPP14", info.Generation);
        Assert.False(info.IsTemplate);
        Assert.Contains(info.Streams, s => s.Presentation == ProjectPresentationKind.View && s.Length > 0);
        Assert.Equal(nameof(ProjectLoadOptions.MaxTasks), Assert.Throws<OfficeLimitExceededException>(() => ProjectDocument.Load(stream, options)).LimitName);
        using var complete = ProjectDocument.Load(stream);
        Assert.Equal(complete.NativeInfo!.ProducerVersion, info.ProducerVersion);
        Assert.Equal(new[] { (1, "Gantt &with Timeline"), (2, "&Gantt Chart"), (3, "Time&line") },
            info.PresentationRecords.Where(item => item.Kind == ProjectPresentationKind.View).Select(item => (item.Id, item.Name)));
        Assert.Equal("&Entry", Assert.Single(info.PresentationRecords, item => item.Kind == ProjectPresentationKind.Table).Name);
        Assert.Equal(complete.NativeInfo.PresentationRecords.Select(item => (item.Kind, item.Id, item.Name)),
            info.PresentationRecords.Select(item => (item.Kind, item.Id, item.Name)));
        Assert.Equal(complete.NativeInfo.Streams.Select(s => (s.Path, s.Length)), info.Streams.Select(s => (s.Path, s.Length)));
        options.MaxInputBytes = stream.Length - 1;
        Assert.Equal(nameof(ProjectLoadOptions.MaxInputBytes), Assert.Throws<OfficeLimitExceededException>(() => ProjectNativeInfo.Read(stream, options)).LimitName);
        Assert.Throws<OperationCanceledException>(() => ProjectNativeInfo.Read(stream, cancellationToken: new CancellationToken(true)));
        Assert.True(stream.CanRead);
    }

    private static byte[] Rewrite(string stream, Action<byte[]> mutation) {
        Assert.True(OfficeCompoundFileReader.TryRead(File.ReadAllBytes(Fixture("delivery.mpp")), out OfficeCompoundFile? compound, out var error), error);
        var changed = (byte[])compound!.Streams[stream].Clone(); mutation(changed);
        return OfficeCompoundFileWriter.Rewrite(compound, new Dictionary<string, byte[]> { [stream] = changed });
    }
    [Theory]
    [InlineData("read-protected.mpp")]
    [InlineData("write-reserved.mpp")]
    public void IndependentlyProtectedInputsAreRejectedExplicitly(string name) {
        var error = Assert.Throws<NotSupportedException>(() => ProjectDocument.Load(Fixture(name, "Project2024Protection")));
        Assert.Contains("Protected MPP", error.Message);
        using var stream = File.OpenRead(Fixture(name, "Project2024Protection"));
        Assert.Throws<NotSupportedException>(() => ProjectNativeInfo.Read(stream));
    }
    [Fact]
    public async Task NativeAsyncPathAndStreamLifecycleRetainsBytesAndCallerOwnership() {
        string path = Fixture("delivery.mpp"); byte[] bytes = File.ReadAllBytes(path);
        using var file = await ProjectDocument.LoadAsync(path);
        using var input = new MemoryStream(bytes); input.Position = 17;
        using var streamed = await ProjectDocument.LoadAsync(input);
        Assert.Equal(17, input.Position); Assert.NotNull(file.NativeInfo); Assert.NotNull(streamed.NativeInfo);
        Assert.Equal(file.AllTasks.Select(t => t.Name), streamed.AllTasks.Select(t => t.Name));
        using var output = new MemoryStream(); await streamed.SaveAsync(output);
        Assert.Equal(bytes, output.ToArray());
        streamed.Dispose(); Assert.True(input.CanRead); Assert.True(output.CanWrite);
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => ProjectDocument.LoadAsync(path, cancellationToken: new CancellationToken(true)));
    }
}
