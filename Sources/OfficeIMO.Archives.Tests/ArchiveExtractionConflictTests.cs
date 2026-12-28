namespace OfficeIMO.Archives.Tests;

public sealed class ArchiveExtractionConflictTests {
    private static readonly DateTimeOffset ArchiveTime = new(2022, 6, 1, 12, 0, 0, TimeSpan.Zero);

    [Theory]
    [InlineData(ArchiveExtractionConflict.Skip, "existing", "existing")]
    [InlineData(ArchiveExtractionConflict.Overwrite, "archived", "archived")]
    [InlineData(ArchiveExtractionConflict.OverwriteIfNewer, "existing", "archived")]
    public void MergingPoliciesDecidePerFile(ArchiveExtractionConflict policy, string newerExisting, string olderExisting) {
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
            new ArchiveExtractionOptions { FileConflict = ArchiveExtractionConflict.Overwrite }));
        Assert.Equal("a file named like the folder", File.ReadAllText(Path.Combine(fixture.Destination, "docs")));
    }

    [Theory]
    [InlineData("IndependentRar5", "stored.rar", "notes/café.txt")]
    [InlineData("IndependentRarLegacy", "executable-624.rar", "MODE.BIN")]
    [InlineData(null, "written.cab", "docs/a.txt")]
    public void MembersMergeByTheirArchivedTimeNotTheExtractionTime(string? folder, string name, string member) {
        using var fixture = new ArchiveFixtures();
        string archive = Path.Combine(folder == null ? fixture.Root : Path.Combine(AppContext.BaseDirectory, "Fixtures", folder), name);
        if (folder == null) TestArchives.Write(ArchiveFormat.Cab, archive, new[] { ArchiveWriteEntry.File(member, new byte[] { 1 }, ArchiveTime.ToLocalTime()) });
        string reference = Path.Combine(fixture.Root, "reference");
        ArchiveReader.Extract(archive, reference, new ArchiveExtractionOptions { IncludeFile = path => path == member });
        DateTime archived = File.GetLastWriteTimeUtc(Path.Combine(reference, member));
        Assert.True(archived < DateTime.UtcNow.AddDays(-1), "The extracted file keeps the archived modification time.");

        string target = Path.Combine(fixture.Destination, member);
        Directory.CreateDirectory(Path.GetDirectoryName(target)!);
        File.WriteAllText(target, "existing");
        File.SetLastWriteTimeUtc(target, archived.AddDays(1));

        ArchiveExtractionResult result = ArchiveReader.Extract(archive, fixture.Destination, new ArchiveExtractionOptions {
            FileConflict = ArchiveExtractionConflict.OverwriteIfNewer, IncludeFile = path => path == member
        });

        Assert.Contains(member, result.SkippedFiles);
        Assert.Equal("existing", File.ReadAllText(target));
        if (folder == null) Assert.Equal(ArchiveTime.UtcDateTime, archived);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void AMemberWithoutACertainlyNewerTimeKeepsTheExistingFile(bool storesATime) {
        using var fixture = new ArchiveFixtures();
        // The cabinet has no date, and the DOS time of the ZIP member may be the same moment as the file's.
        DateTime existing = storesATime ? new DateTime(2024, 3, 4, 5, 6, 7) : new DateTime(1990, 1, 1);
        byte[] bytes = storesATime ? ArchiveZipInspectionTests.Zip(("a.txt", "archived")) : ArchiveFixtures.StoredCab("a.txt", new byte[] { 1 });
        if (storesATime) {
            foreach (int time in new[] { 10, ArchiveZipInspectionTests.Central(bytes) + 12 }) {
                ArchiveZipInspectionTests.Set16(bytes, time, 5 << 11 | 6 << 5 | 8 / 2);
                ArchiveZipInspectionTests.Set16(bytes, time + 2, 44 << 9 | 3 << 5 | 4);
            }
        }
        string archive = fixture.Package(bytes), target = Path.Combine(fixture.Destination, "a.txt");
        Directory.CreateDirectory(fixture.Destination);
        File.WriteAllText(target, "existing");
        File.SetLastWriteTime(target, existing);

        ArchiveExtractionResult result = ArchiveReader.Extract(archive, fixture.Destination,
            new ArchiveExtractionOptions { FileConflict = ArchiveExtractionConflict.OverwriteIfNewer });

        Assert.Equal("a.txt", Assert.Single(result.SkippedFiles));
        Assert.Equal("existing", File.ReadAllText(target));
    }

    [Fact]
    public void AnEarlierUtcTimeInTheLocalZipHeaderKeepsTheExistingFile() {
        using var fixture = new ArchiveFixtures();
        // The directory only has the DOS time, 1980. The local header says that the member is from 1974.
        byte[] utc = { 0x55, 0x54, 5, 0, 1, 0, 0, 0, 8 };
        string archive = fixture.Package(ArchiveZipUnicodePathTests.StoredZip(Encoding.ASCII.GetBytes("a.txt"), Array.Empty<byte>(), utc));
        string target = Path.Combine(fixture.Destination, "a.txt");
        Directory.CreateDirectory(fixture.Destination);
        File.WriteAllText(target, "existing");
        File.SetLastWriteTimeUtc(target, new DateTime(1976, 1, 1, 0, 0, 0, DateTimeKind.Utc));

        ArchiveExtractionResult result = ArchiveReader.Extract(archive, fixture.Destination,
            new ArchiveExtractionOptions { FileConflict = ArchiveExtractionConflict.OverwriteIfNewer });

        Assert.Equal("a.txt", Assert.Single(result.SkippedFiles));
        Assert.Equal("existing", File.ReadAllText(target));
    }
}
