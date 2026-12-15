namespace OfficeIMO.Archives.Tests;

public sealed class ArchiveExtractionOverwriteTests {
    private static readonly DateTimeOffset ArchiveTime = new(2022, 6, 1, 12, 0, 0, TimeSpan.Zero);

    [Theory]
    [InlineData(ArchiveExtractionOverwrite.Skip, "existing", "existing")]
    [InlineData(ArchiveExtractionOverwrite.Overwrite, "archived", "archived")]
    [InlineData(ArchiveExtractionOverwrite.OverwriteIfNewer, "existing", "archived")]
    public void MergingPoliciesDecidePerFile(ArchiveExtractionOverwrite policy, string newerExisting, string olderExisting) {
        using var fixture = new ArchiveFixtures();
        string archive = Path.Combine(fixture.Root, "merge.zip");
        TestArchives.Write(ArchiveFormat.Zip, archive, new[] {
            ArchiveWriteEntry.File("newer.txt", Encoding.ASCII.GetBytes("archived"), ArchiveTime),
            ArchiveWriteEntry.File("older.txt", Encoding.ASCII.GetBytes("archived"), ArchiveTime),
            ArchiveWriteEntry.File("docs/fresh.txt", Encoding.ASCII.GetBytes("fresh"), ArchiveTime)
        });
        string destination = fixture.Destination;
        Directory.CreateDirectory(destination);
        File.WriteAllText(Path.Combine(destination, "newer.txt"), "existing");
        File.SetLastWriteTimeUtc(Path.Combine(destination, "newer.txt"), ArchiveTime.UtcDateTime.AddDays(1));
        File.WriteAllText(Path.Combine(destination, "older.txt"), "existing");
        File.SetLastWriteTimeUtc(Path.Combine(destination, "older.txt"), ArchiveTime.UtcDateTime.AddDays(-1));
        File.WriteAllText(Path.Combine(destination, "unrelated.txt"), "kept");

        ArchiveExtractionResult result = ArchiveReader.Extract(archive, destination, new ArchiveExtractionOptions { FileConflict = policy });

        Assert.Equal(newerExisting, File.ReadAllText(Path.Combine(destination, "newer.txt")));
        Assert.Equal(olderExisting, File.ReadAllText(Path.Combine(destination, "older.txt")));
        Assert.Equal("fresh", File.ReadAllText(Path.Combine(destination, "docs", "fresh.txt")));
        Assert.Equal("kept", File.ReadAllText(Path.Combine(destination, "unrelated.txt")));
        var expectedSkipped = new[] { "newer.txt", "older.txt" }
            .Where(name => File.ReadAllText(Path.Combine(destination, name)) == "existing").ToArray();
        Assert.Equal(expectedSkipped, result.SkippedFiles);
        Assert.DoesNotContain(result.Files, file => expectedSkipped.Contains(file.RelativePath));
        Assert.Empty(Directory.GetDirectories(fixture.Root, ".officeimo-archive-*"));
    }

    [Fact]
    public void DefaultPolicyStillRequiresAnEmptyDestinationAndFoldersNeverReplaceFiles() {
        using var fixture = new ArchiveFixtures();
        string archive = Path.Combine(fixture.Root, "fail.zip");
        TestArchives.Write(ArchiveFormat.Zip, archive, new[] { ArchiveWriteEntry.File("docs/a.txt", new byte[] { 1 }) });
        Directory.CreateDirectory(fixture.Destination);
        File.WriteAllText(Path.Combine(fixture.Destination, "docs"), "a file named like the folder");

        Assert.Throws<IOException>(() => ArchiveReader.Extract(archive, fixture.Destination));
        Assert.Throws<IOException>(() => ArchiveReader.Extract(archive, fixture.Destination,
            new ArchiveExtractionOptions { FileConflict = ArchiveExtractionOverwrite.Overwrite }));
        Assert.Equal("a file named like the folder", File.ReadAllText(Path.Combine(fixture.Destination, "docs")));
    }

    [Theory]
    [InlineData("IndependentRar5", "stored.rar", "notes/café.txt")]
    [InlineData("IndependentRarLegacy", "executable-624.rar", "MODE.BIN")]
    public void RarMembersMergeByTheirArchivedTimeNotTheExtractionTime(string folder, string name, string member) {
        using var fixture = new ArchiveFixtures();
        string archive = Path.Combine(AppContext.BaseDirectory, "Fixtures", folder, name);
        string reference = Path.Combine(fixture.Root, "reference");
        ArchiveReader.Extract(archive, reference, new ArchiveExtractionOptions { IncludeFile = path => path == member });
        DateTime archived = File.GetLastWriteTimeUtc(Path.Combine(reference, member));
        Assert.True(archived < DateTime.UtcNow.AddDays(-1), "The extracted file keeps the archived modification time.");

        string target = Path.Combine(fixture.Destination, member);
        Directory.CreateDirectory(Path.GetDirectoryName(target)!);
        File.WriteAllText(target, "existing");
        File.SetLastWriteTimeUtc(target, archived.AddDays(1));

        ArchiveExtractionResult result = ArchiveReader.Extract(archive, fixture.Destination, new ArchiveExtractionOptions {
            FileConflict = ArchiveExtractionOverwrite.OverwriteIfNewer, IncludeFile = path => path == member
        });

        Assert.Contains(member, result.SkippedFiles);
        Assert.Equal("existing", File.ReadAllText(target));
    }
}
