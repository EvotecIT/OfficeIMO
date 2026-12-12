using OfficeIMO.Core.Internal;

namespace OfficeIMO.Project.Tests;

public sealed class ProjectSubprojectTests {
    private static string Fixture(string extension) => ProjectNativeTests.Fixture("Master." + extension, "Project2024Insertions");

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
