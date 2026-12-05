namespace OfficeIMO.Archives.Tests;

public sealed class MsiPassiveMetadataTests {
    [Fact]
    public void ReadsAuthoredMetadataWithoutFileTablesOrEvaluatingActionValues() {
        using var source = new MemoryStream(ArchiveFixtures.MsiMetadataOnly()) { Position = 17 };
        MsiPackageMetadata metadata = ArchiveInspector.ReadMsiMetadata(source);
        Assert.Equal(17, source.Position);
        Assert.Equal("Metadata sample", metadata.ProductName);
        Assert.Equal("4.2.1", metadata.ProductVersion);
        Assert.Equal("Fictional publisher", metadata.Manufacturer);
        Assert.Equal("2", metadata.AllUsers);
        Assert.Equal("Example author", metadata.Summary!.Author);
        Assert.Equal(new DateTime(2020, 3, 5, 6, 7, 8, DateTimeKind.Utc), metadata.Summary.CreatedUtc);
        MsiCustomActionEntry action = Assert.Single(metadata.CustomActions);
        Assert.Equal("SetLabel", action.Action);
        Assert.Equal(51, action.Type);
        Assert.Equal("LABEL", action.Source);
        Assert.Equal("[ProductName]", action.Target);
        Assert.Null(action.ExtendedType);

        MsiPackageMetadata properties = ArchiveInspector.ReadMsiMetadata(source, includeSummary: false, includeCustomActions: false);
        Assert.Equal(metadata.ProductName, properties.ProductName);
        Assert.Null(properties.Summary);
        Assert.Empty(properties.CustomActions);
    }

    [Fact]
    public void RejectsAmbiguousAuthoredProductIdentityAndRestoresInputPosition() {
        using var source = new MemoryStream(ArchiveFixtures.MsiMetadataOnly(duplicateProperty: true)) { Position = 10 };
        var error = Assert.Throws<ArchiveCorruptionException>(() => ArchiveInspector.ReadMsiMetadata(source));
        Assert.Contains("repeats an identifier", error.Message);
        Assert.Equal(10, source.Position);
    }
}
