using OfficeIMO.Core.Internal;

namespace OfficeIMO.Project.Tests;

public sealed class ProjectNativeWeeklyUpdateLagFormatTests {
    [Fact]
    public void StrictLagUpdateRetainsTheNativeWorkingDayAlias() {
        const uint lagFormat = 0x0e40000a;
        const string dependencyPrefix = "   114/TBkndCons/";
        const string fixedData = dependencyPrefix + "FixedData";
        string path = ProjectNativeTests.Fixture("flat-before.mpp", "Project2024WeeklyUpdate");
        var source = ReadCompound(File.ReadAllBytes(path));
        var properties = ProjectNativeProperties.Read(source.Streams["   114/Props"], default);
        var table = new ProjectNativeTable(source, "TBkndCons", properties[0x03000018], properties[0x00020018], 1000, default);
        var link = Assert.Single(table.Records);
        var field = table.Fields[lagFormat];
        Assert.Equal(10, field.Source);
        Assert.False(field.Secondary);
        Assert.Equal(2, field.Size);
        int rowOffset = BitConverter.ToInt32(source.Streams[dependencyPrefix + "FixedMeta"], 16 + link.MetadataIndex * table.MetadataWidth + 4);
        int formatOffset = rowOffset + field.Offset;
        byte[] dependencyData = (byte[])source.Streams[fixedData].Clone();
        Assert.Equal((short)7, BitConverter.ToInt16(dependencyData, formatOffset));
        Buffer.BlockCopy(BitConverter.GetBytes((short)21), 0, dependencyData, formatOffset, 2);
        byte[] input = OfficeCompoundFileWriter.Rewrite(source, new Dictionary<string, byte[]> { [fixedData] = dependencyData });

        using var document = ProjectDocument.Load(new MemoryStream(input));
        var dependency = Assert.Single(document.Dependencies);
        Assert.Equal(ProjectDuration.WorkingDays(0), dependency.Lag);

        var lag = ProjectDuration.WorkingDays(1);
        document.ApplyDependencyLag(document.PreviewDependencyLag(dependency, lag));
        var assessment = document.AssessSave();
        assessment.ThrowIfErrors();
        assessment.ThrowIfLoss();
        using var output = new MemoryStream();
        document.Save(output);

        var saved = ReadCompound(output.ToArray());
        Assert.Equal((short)21, BitConverter.ToInt16(saved.Streams[fixedData], formatOffset));
        output.Position = 0;
        using var reopened = ProjectDocument.Load(output);
        var savedDependency = Assert.Single(reopened.Dependencies);
        Assert.Equal(lag, savedDependency.Lag);
        Assert.Equal(new DateTime(2026, 10, 12, 17, 0, 0), savedDependency.Successor.Finish);
    }

    private static OfficeCompoundFile ReadCompound(byte[] bytes) {
        Assert.True(OfficeCompoundFileReader.TryRead(bytes, out OfficeCompoundFile? file, out var error), error);
        return file!;
    }
}
