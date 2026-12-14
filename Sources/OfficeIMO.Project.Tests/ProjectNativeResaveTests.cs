using OfficeIMO.Core.Internal;

namespace OfficeIMO.Project.Tests;

public sealed class ProjectNativeResaveTests {
    [Fact]
    public void AnUnrecognizedNativeFormulaPreventsStrictResourceAppend() {
        var path = ProjectNativeTests.Fixture("Staggered.mpp", "Project2024Contours");
        Assert.True(OfficeCompoundFileReader.TryRead(File.ReadAllBytes(path), out OfficeCompoundFile? source, out var error), error);
        const string props = "   114/Props";
        var fields = new ProjectNativePropertySet(source!.Streams[props], default);
        // A single producer formula with an unknown resource field identity.
        var fixture = ProjectNativeTests.Fixture("Formulas.mpp", "Project2024Formulas");
        Assert.True(OfficeCompoundFileReader.TryRead(File.ReadAllBytes(fixture), out OfficeCompoundFile? sample, out error), error);
        var directory = ProjectNativeProperties.Read(sample!.Streams[props], default)[0x02401390];
        int offset = directory.Int32(12);
        var formula = directory.Slice(offset, directory.Int32(20) - offset).Copy();
        var unknown = new byte[16 + formula.Length];
        BitConverter.GetBytes(unknown.Length).CopyTo(unknown, 0);
        BitConverter.GetBytes(1).CopyTo(unknown, 4);
        BitConverter.GetBytes(0x0c40ffff).CopyTo(unknown, 8);
        BitConverter.GetBytes(16).CopyTo(unknown, 12);
        formula.CopyTo(unknown, 16);
        fields.Set(0x02401390, 0, unknown);
        var bytes = OfficeCompoundFileWriter.Rewrite(source, new Dictionary<string, byte[]> {
            [props] = fields.Serialize(int.MaxValue, default)
        });
        using var project = ProjectDocument.Load(new MemoryStream(bytes));
        var resource = project.Resources.AddWork("Inspector");
        resource.Calendar = project.Calendars.Add("Inspector", project.Calendar);
        resource.StandardRate = 110;
        resource.MaxUnits = ProjectUnits.Percent(100);
        Assert.Contains(project.AssessSave().Diagnostics, d => d.Code == "PROJECT_NATIVE_STRUCTURAL_OPAQUE");
        using var output = new MemoryStream();
        Assert.ThrowsAny<InvalidOperationException>(() => project.Save(output));
        Assert.Empty(output.ToArray());
    }

    [Theory]
    [InlineData("Project2024Contours", "Staggered.mpp", 3, 8)]
    [InlineData("Project2024", "delivery.mpp", 2, 3)]
    public void AppendingAnUnassignedResourceKeepsExistingRowsAndPresentationStreams(string fixture, string name, int displayId, int assignments) {
        var bytes = File.ReadAllBytes(ProjectNativeTests.Fixture(name, fixture));
        Assert.True(OfficeCompoundFileReader.TryRead(bytes, out OfficeCompoundFile? original, out var error), error);
        using var source = ProjectDocument.Load(new MemoryStream(bytes));
        var resource = source.Resources.AddWork("Inspector");
        resource.Calendar = source.Calendars.Add(resource.Name!, source.Calendar);
        resource.StandardRate = 110;
        resource.MaxUnits = ProjectUnits.Percent(100);
        using var output = new MemoryStream();
        source.Save(output);
        AssertOriginalRecords(original!, output.ToArray());
        output.Position = 0;
        using var copy = ProjectDocument.Load(output);
        var added = copy.Resources.GetByUid(resource.Uid);
        Assert.Equal(displayId, added.DisplayId);
        Assert.Equal(110m, added.StandardRate);
        Assert.Same(copy.Calendar, added.Calendar!.BaseCalendar);
        Assert.Equal(assignments, copy.Assignments.Count);
        Assert.Equal(source.Assignments.Select(a => (a.Uid, a.Task?.Uid, a.Resource?.Uid, a.Work, a.Cost)),
            copy.Assignments.Select(a => (a.Uid, a.Task?.Uid, a.Resource?.Uid, a.Work, a.Cost)));

        var nextResource = copy.Resources.AddWork("Verifier");
        nextResource.Calendar = copy.Calendars.Add("Verifier", copy.Calendar);
        nextResource.StandardRate = 145;
        nextResource.MaxUnits = ProjectUnits.Percent(100);
        var planner = copy.Resources.AddWork("Planner Łódź");
        planner.Calendar = copy.Calendars.Add(planner.Name!, copy.Calendar);
        planner.StandardRate = 95;
        planner.MaxUnits = ProjectUnits.Percent(50);
        copy.Resources.GetByUid(1).StandardRate = 150;
        Assert.Contains(copy.AssessSave().Diagnostics, d => d.Code == "PROJECT_NATIVE_STRUCTURAL_OPAQUE");
        copy.Resources.GetByUid(1).StandardRate = 125;
        using var second = new MemoryStream();
        copy.Save(second);
        Assert.True(OfficeCompoundFileReader.TryRead(output.ToArray(), out OfficeCompoundFile? prior, out error), error);
        AssertOriginalRecords(prior!, second.ToArray());
        second.Position = 0;
        using var reopened = ProjectDocument.Load(second);
        Assert.Equal("Verifier", reopened.Resources.GetByUid(nextResource.Uid).Calendar!.Name);
        var savedPlanner = reopened.Resources.GetByUid(planner.Uid);
        Assert.Equal(displayId + 2, savedPlanner.DisplayId);
        Assert.Equal("Planner Łódź", savedPlanner.Calendar!.Name);
        Assert.Same(reopened.Calendar, savedPlanner.Calendar.BaseCalendar);
        Assert.Equal(95m, savedPlanner.StandardRate);
        Assert.Equal(.5m, savedPlanner.MaxUnits!.Value.Value);
        Assert.NotSame(savedPlanner.Calendar, reopened.Resources.GetByUid(nextResource.Uid).Calendar);
        Assert.Equal(assignments, reopened.Assignments.Count);
    }

    private static void AssertOriginalRecords(OfficeCompoundFile original, byte[] bytes) {
        Assert.True(OfficeCompoundFileReader.TryRead(bytes, out OfficeCompoundFile? saved, out var error), error);
        foreach (var pair in original.Streams) {
            var next = saved!.Streams[pair.Key];
            if (pair.Key == "   114/Props") continue;
            if (pair.Key.StartsWith("   114/TBkndRsc/", StringComparison.Ordinal) ||
                pair.Key.StartsWith("   114/TBkndCal/", StringComparison.Ordinal)) {
                int header = pair.Key.EndsWith("VarMeta", StringComparison.Ordinal) ? 24 :
                    pair.Key.EndsWith("Meta", StringComparison.Ordinal) ? 16 : 0;
                Assert.Equal(pair.Value.Skip(header), next.Take(pair.Value.Length).Skip(header));
            } else Assert.Equal(pair.Value, next);
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void PaddedAndPackedAliasOffsetsSurviveAResize(bool packed) {
        var bytes = File.ReadAllBytes(ProjectNativeTests.Fixture("Aliases.mpp", "Project2024Resave"));
        if (packed) {
            var props = File.ReadAllBytes(ProjectNativeTests.Fixture("CompactProps.bin", "Project2024Resave"));
            Assert.True(OfficeCompoundFileReader.TryRead(bytes, out OfficeCompoundFile? file, out var error), error);
            bytes = OfficeCompoundFileWriter.Rewrite(file!, new Dictionary<string, byte[]> { ["   114/TBkndTask/Props"] = props });
        }
        using var project = ProjectDocument.Load(new MemoryStream(bytes));
        Check(project, "Work package");
        using var same = new MemoryStream();
        project.Save(same);
        Assert.Equal(bytes, same.ToArray());
        project.CustomFields.Single(d => d.FieldId == "188743732").Alias = "Planned start – Łódź";
        using var output = new MemoryStream();
        project.Save(output, new ProjectSaveOptions { LossPolicy = OfficeLossPolicy.Report });
        using var edited = ProjectDocument.Load(new MemoryStream(output.ToArray()));
        Check(edited, "Planned start – Łódź");

        static void Check(ProjectDocument document, string middle) {
            Assert.Equal("Area", document.CustomFields.Single(d => d.FieldId == "188743731").Alias);
            Assert.Equal(middle, document.CustomFields.Single(d => d.FieldId == "188743732").Alias);
            Assert.Equal("Owner Łódź", document.CustomFields.Single(d => d.FieldId == "188743733").Alias);
            Assert.Equal("Delivery", document.Tasks.GetByUid(1).CustomFields.Single(d => d.FieldId == "188743734").Value);
        }
    }

    [Fact]
    public void CompactedAssignmentsIgnoreOnlyVerifiedDeletedSlots() {
        var bytes = File.ReadAllBytes(ProjectNativeTests.Fixture("Plan.mpp", "Project2024BaselineCost"));
        Assert.True(OfficeCompoundFileReader.TryRead(bytes, out OfficeCompoundFile? file, out var error), error);
        const string prefix = "   114/TBkndAssn/";
        var updates = new Dictionary<string, byte[]>();
        foreach (var name in new[] { "FixedMeta", "Fixed2Meta" }) {
            var metadata = (byte[])file!.Streams[prefix + name].Clone();
            int width = (metadata.Length - 16) / 6;
            for (int i = 0; i < 3; i++)
                Buffer.BlockCopy(metadata, 16 + (2 * i + 1) * width, metadata, 16 + i * width, width);
            metadata[8] = 3;
            updates[prefix + name] = metadata;
        }
        using var project = ProjectDocument.Load(new MemoryStream(OfficeCompoundFileWriter.Rewrite(file!, updates)));
        Assert.Equal(new[] { 2, 4, 6 }, project.Assignments.Select(a => a.Uid));
        Assert.All(project.Assignments, a => Assert.Equal(11, a.Baselines.Count));
        var secondary = updates[prefix + "Fixed2Meta"];
        int deleted = 16 + 4 * ((secondary.Length - 16) / 6);
        foreach (int offset in new[] { 4, 8 }) {
            secondary[deleted + offset] ^= 1;
            var malformed = OfficeCompoundFileWriter.Rewrite(file!, updates);
            Assert.Equal(OfficeLimitOwners.Project, Assert.Throws<OfficeInvalidFileException>(() => ProjectDocument.Load(new MemoryStream(malformed))).Owner);
            secondary[deleted + offset] ^= 1;
        }
    }
    [Fact]
    public void ResavedAssignmentTableAcceptsOnlyRepeatedOffsetPairsAfterTheDeclaredRows() {
        var bytes = File.ReadAllBytes(ProjectNativeTests.Fixture("rich-fields.mpp", "Project2024Semantics"));
        Assert.True(OfficeCompoundFileReader.TryRead(bytes, out OfficeCompoundFile? file, out var error), error);
        const string prefix = "   114/TBkndAssn/";
        var updates = new Dictionary<string, byte[]>();
        foreach (var name in new[] { "FixedMeta", "Fixed2Meta" }) {
            var metadata = (byte[])file!.Streams[prefix + name].Clone();
            int width = (metadata.Length - 16) / 5;
            for (int i = 0; i < 3; i++)
                Buffer.BlockCopy(metadata, 16 + new[] { 1, 3, 4 }[i] * width, metadata, 16 + i * width, width);
            metadata[8] = 3;
            updates[prefix + name] = metadata;
        }
        var compacted = OfficeCompoundFileWriter.Rewrite(file!, updates);
        using var project = ProjectDocument.Load(new MemoryStream(compacted));
        Assert.Equal(new[] { 2, 4, 5 }, project.Assignments.Select(a => a.Uid));
        using var copy = new MemoryStream();
        project.Save(copy);
        Assert.Equal(compacted, copy.ToArray());
        var secondary = updates[prefix + "Fixed2Meta"];
        secondary[20 + 3 * ((secondary.Length - 16) / 5)] ^= 1;
        var inconsistent = OfficeCompoundFileWriter.Rewrite(file!, updates);
        Assert.Equal(OfficeLimitOwners.Project, Assert.Throws<OfficeInvalidFileException>(() => ProjectDocument.Load(new MemoryStream(inconsistent))).Owner);
    }
}
