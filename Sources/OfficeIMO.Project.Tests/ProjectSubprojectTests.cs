using OfficeIMO.Core.Internal;

namespace OfficeIMO.Project.Tests;

public sealed class ProjectSubprojectTests {
    private static string Fixture(string extension) => ProjectNativeTests.Fixture("Master." + extension, "Project2024Insertions");

    [Fact]
    public void ExternalPredecessorKeepsTheRemoteDisplayIdAndReservedNativeRow() {
        var path = ProjectNativeTests.Fixture("Predecessor.mpp", "Project2024Insertions");
        using var master = ProjectDocument.Load(path);
        using var reference = ProjectDocument.Load(ProjectNativeTests.Fixture("Predecessor.xml", "Project2024Insertions"));
        var link = Assert.Single(master.Dependencies);
        Assert.True(link.CrossProject);
        Assert.Null(link.Predecessor);
        Assert.Equal(Assert.Single(reference.Dependencies).CrossProjectName, link.CrossProjectName);
        Assert.EndsWith(@"\Child.mpp\2", link.CrossProjectName);
        var local = Assert.Single(master.AllTasks, t => t.Uid != 0);
        Assert.Equal(1, local.DisplayId);
        Assert.True(master.CalculateSchedule().Report.HasErrors);

        using var owner = ProjectDocument.Create();
        owner.Settings.StartDate = new DateTime(2026, 10, 5, 8, 0, 0);
        owner.Calendar = owner.Calendars.AddStandardWorkingWeek();
        owner.Tasks.Add("Other").Duration = ProjectDuration.WorkingDays(1);
        owner.Tasks.Add("Prepare").Duration = ProjectDuration.WorkingDays(1);
        var predecessor = owner.Tasks.Add("External check");
        predecessor.Duration = ProjectDuration.WorkingDays(3);
        owner.Tasks.Remove(owner.Tasks.GetByUid(1), ProjectRemovalMode.RejectIfReferenced);
        owner.NormalizeDisplayIds();
        Assert.Equal(3, predecessor.Uid);
        Assert.Equal(2, predecessor.DisplayId);
        int calls = 0;
        var result = master.CalculateSchedule(new ProjectScheduleOptions {
            ExternalProjectResolver = (_, name, _) => {
                calls++;
                Assert.EndsWith(@"\Child.mpp", name);
                return owner;
            }
        });
        result.Report.ThrowIfErrors();
        Assert.Equal(1, calls);
        Assert.Equal(new DateTime(2026, 10, 8, 8, 0, 0), result.Tasks.Single(t => t.TaskUid == 1).Start);
        local.Name = "Local changed";
        using var updated = master.Clone();
        Assert.Equal("Local changed", updated.Tasks.GetByUid(1).Name);
        Assert.Equal(link.CrossProjectName, Assert.Single(updated.Dependencies).CrossProjectName);
        Assert.NotEqual(2, updated.Tasks.Add("Next").Uid);
        Assert.Contains(updated.AssessSave().Diagnostics, d => d.Code == "PROJECT_NATIVE_EXTERNAL_STRUCTURE");
    }

    [Theory]
    [InlineData("mpp")]
    [InlineData("xml")]
    public void InsertionsStayInertAndKeepTheirTaskIdentity(string extension) {
        using var master = ProjectDocument.Load(Fixture(extension));
        Assert.Null(master.Tasks.GetByUid(1).Subproject);
        var child = master.Tasks.GetByUid(2).Subproject!;
        var other = master.Tasks.GetByUid(4).Subproject!;
        Assert.EndsWith(@"\Child.mpp", child.Name);
        Assert.True(child.IsReadOnly);
        Assert.EndsWith(@"\Other.mpp", other.Name);
        Assert.False(other.IsReadOnly);
        int calls = 0;
        var result = master.CalculateSchedule(new ProjectScheduleOptions {
            ExternalProjectResolver = (_, _, _) => { calls++; return null; }
        });
        Assert.Equal(0, calls);
        Assert.True(result.Report.HasErrors);
        Assert.Contains(result.Report.Diagnostics, d => d.Code == "PROJECT_SUBPROJECT_SCHEDULING" && d.Location == "/Task[UID=2]");
        master.Tasks.GetByUid(1).Name = "Local changed";
        using var saved = new MemoryStream();
        master.Save(saved);
        saved.Position = 0;
        using var copy = ProjectDocument.Load(saved);
        Assert.Equal("Local changed", copy.Tasks.GetByUid(1).Name);
        Assert.Equal(child.Name, copy.Tasks.GetByUid(2).Subproject!.Name);
        Assert.True(copy.Tasks.GetByUid(2).Subproject!.IsReadOnly);
        Assert.Equal(other.Name, copy.Tasks.GetByUid(4).Subproject!.Name);
        Assert.False(copy.Tasks.GetByUid(4).Subproject!.IsReadOnly);
        if (extension == "mpp")
            Assert.Equal(2, copy.AssessSave("copy.xml").Diagnostics.Count(d => d.Code == "PROJECT_SUBPROJECT_LOSS"));
    }

    [Theory]
    [InlineData("Predecessor.mpp")]
    [InlineData("Master.mpp")]
    public void MissingCatalogCannotTurnLinkedRowsIntoLocalTasks(string name) {
        var path = ProjectNativeTests.Fixture(name, "Project2024Insertions");
        Assert.True(OfficeCompoundFileReader.TryRead(File.ReadAllBytes(path), out OfficeCompoundFile? file, out var error), error);
        const string properties = "   114/Props";
        var data = file!.Streams[properties].ToArray();
        int offset = 16;
        int count = BitConverter.ToUInt16(data, 12);
        for (int i = 0; i < count; i++) {
            int length = BitConverter.ToInt32(data, offset);
            if (BitConverter.ToUInt32(data, offset + 4) is 0x02400084 or 0x024000a2 or 0x024000a4)
                data[offset + 7] = 0x75;
            offset += 12 + length + (length & 1);
        }
        var damaged = OfficeCompoundFileWriter.Rewrite(file, new Dictionary<string, byte[]> { [properties] = data });
        using var master = ProjectDocument.Load(new MemoryStream(damaged));
        Assert.Contains(master.ReadDiagnostics, d => d.Code == "PROJECT_NATIVE_SUBPROJECT_CATALOG");
        Assert.True(master.CalculateSchedule().Report.HasErrors);
        using var saved = new MemoryStream();
        master.Save(saved);
        Assert.Equal(damaged, saved.ToArray());
    }

    [Fact]
    public void MalformedSecondOffsetKeepsTheWholeCatalogOpaque() {
        var bytes = File.ReadAllBytes(Fixture("mpp"));
        Assert.True(OfficeCompoundFileReader.TryRead(bytes, out OfficeCompoundFile? file, out var error), error);
        const string properties = "   114/Props";
        var catalog = ProjectNativeProperties.Read(file!.Streams[properties], default)[0x024000a2];
        var invalid = catalog.Copy();
        invalid[36] = invalid[37] = 0xff;
        var edited = OfficeCompoundFileWriter.Rewrite(file,
            new Dictionary<string, byte[]> { [properties] = catalog.CopyStreamWithReplacement(invalid) });
        using var master = ProjectDocument.Load(new MemoryStream(edited));
        Assert.Contains(master.ReadDiagnostics, d => d.Code == "PROJECT_NATIVE_SUBPROJECT_CATALOG");
        Assert.All(master.AllTasks, task => Assert.Null(task.Subproject));
        Assert.True(master.CalculateSchedule().Report.HasErrors);
        using var saved = new MemoryStream();
        master.Save(saved);
        Assert.Equal(edited, saved.ToArray());
    }
}
