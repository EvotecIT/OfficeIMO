namespace OfficeIMO.Archives.Tests;

[CollectionDefinition(nameof(CabArchiveFilePublicationTests), DisableParallelization = true)]
public sealed class CabArchiveFilePublicationCollection {
}

[Collection(nameof(CabArchiveFilePublicationTests))]
public sealed class CabArchiveFilePublicationTests {
    [Fact]
    public void RelativeDestinationStaysInTheOriginalDirectoryWhenASourceChangesTheWorkingDirectory() {
        using var fixture = new ArchiveFixtures();
        string other = Directory.CreateDirectory(Path.Combine(fixture.Root, "other")).FullName;
        string original = Directory.GetCurrentDirectory();
        try {
            Directory.SetCurrentDirectory(fixture.Root);
            TestArchives.Write(ArchiveFormat.Cab, "created.cab", new[] {
                ArchiveWriteEntry.File("payload", () => {
                    Directory.SetCurrentDirectory(other);
                    return new MemoryStream(new byte[] { 42 });
                })
            });
        } finally {
            Directory.SetCurrentDirectory(original);
        }

        Assert.Empty(Directory.EnumerateFileSystemEntries(other));
        using var cabinet = ArchiveReader.Open(Path.Combine(fixture.Root, "created.cab"));
        using var member = cabinet.OpenRead(0);
        Assert.Equal(42, member.ReadByte());
        Assert.Equal(-1, member.ReadByte());
    }
}
