using OfficeIMO.Core.Internal;

namespace OfficeIMO.Project.Tests;

public sealed class ProjectNativeResaveTests {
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
        project.Save(output, new ProjectSaveOptions { AllowLoss = true });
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
        Assert.Throws<InvalidDataException>(() => ProjectDocument.Load(new MemoryStream(inconsistent)));
    }
}
