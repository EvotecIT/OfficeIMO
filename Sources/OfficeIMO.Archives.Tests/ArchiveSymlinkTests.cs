#if NET8_0_OR_GREATER
namespace OfficeIMO.Archives.Tests;

/// <summary>Protects extraction beneath normal Unix aliases and the controlled staging link boundary.</summary>
public sealed class ArchiveSymlinkTests {
    [UnixSymlinkFact]
    public void AFolderReachedThroughALinkDoesNotArchiveTheDestination() {
        using var fixture = new ArchiveFixtures();
        string source = Path.Combine(fixture.Root, "source"), alias = Path.Combine(fixture.Root, "alias"), archive = Path.Combine(source, "backup.zip");
        Directory.CreateDirectory(source);
        File.WriteAllText(Path.Combine(source, "a.txt"), "a");
        File.WriteAllText(archive, "an earlier backup");
        Directory.CreateSymbolicLink(alias, source);

        ArchiveWriter.CreateFromDirectory(alias, archive);

        using ArchiveReader reader = ArchiveReader.Open(archive);
        Assert.Equal("a.txt", Assert.Single(reader.Entries).Path);
    }

    [LinuxFact]
    public void AHardLinkOfTheDestinationThatDiffersOnlyInCaseIsArchived() {
        using var fixture = new ArchiveFixtures();
        string source = Path.Combine(fixture.Root, "source"), archive = Path.Combine(source, "backup.zip");
        Directory.CreateDirectory(source);
        File.WriteAllText(archive, "an earlier backup");
        Assert.Equal(0, HardLink(archive, Path.Combine(source, "BACKUP.zip")));

        ArchiveWriter.CreateFromDirectory(source, archive);

        using ArchiveReader reader = ArchiveReader.Open(archive);
        using var text = new StreamReader(reader.OpenRead("BACKUP.zip"));
        Assert.Equal("an earlier backup", text.ReadToEnd());
        Assert.Single(reader.Entries);
    }

    [UnixSymlinkFact]
    public void CallerSymlinkedAncestorCanHostPackageAndDestination() {
        using var fixture = new ArchiveFixtures();
        string physical = Path.Combine(fixture.Root, "physical");
        Directory.CreateDirectory(physical);
        string alias = Path.Combine(fixture.Root, "alias");
        Directory.CreateSymbolicLink(alias, physical);
        File.WriteAllBytes(Path.Combine(physical, "package.cab"), ArchiveFixtures.StoredCab("nested/file.txt", Encoding.UTF8.GetBytes("hello")));

        var result = ArchiveReader.Extract(Path.Combine(alias, "package.cab"), Path.Combine(alias, "output"));

        Assert.Equal("nested/file.txt", Assert.Single(result.Files).RelativePath);
        Assert.Equal("hello", File.ReadAllText(Path.Combine(physical, "output", "nested", "file.txt")));
        Assert.Empty(Directory.GetDirectories(physical, ".officeimo-archive-*"));
    }

    [UnixSymlinkFact]
    public void ReadOnlyPackageSymlinkCanBeOpened() {
        using var fixture = new ArchiveFixtures();
        string package = fixture.Package(ArchiveFixtures.StoredCab("file.txt", Encoding.UTF8.GetBytes("hello")));
        string alias = Path.Combine(fixture.Root, "linked-package.cab");
        File.CreateSymbolicLink(alias, package);

        var result = ArchiveReader.Extract(alias, fixture.Destination);

        Assert.Equal("file.txt", Assert.Single(result.Files).RelativePath);
        Assert.Equal("hello", File.ReadAllText(Path.Combine(fixture.Destination, "file.txt")));
    }

    [UnixSymlinkFact]
    public void SplitSevenZipDiscoveryRejectsLinkedSiblings() {
        using var fixture = new ArchiveFixtures();
        byte[] archive = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Fixtures",
            "IndependentSevenZipEnvelope", "lzma2-solid-encoded.7z"));
        string first = Path.Combine(fixture.Root, "fixture.7z.001");
        string tail = Path.Combine(fixture.Root, "independent-target");
        string link = Path.Combine(fixture.Root, "fixture.7z.002");
        File.WriteAllBytes(first, archive.Take(32).ToArray());
        File.WriteAllBytes(tail, archive.Skip(32).ToArray());
        File.CreateSymbolicLink(link, tail);

        Assert.Throws<IOException>(() => ArchiveExtractor.ExtractSevenZipVolumes(first, fixture.Destination));
        Assert.False(Directory.Exists(fixture.Destination));
        Assert.Equal(tail, new FileInfo(link).LinkTarget);
    }

    [UnixSymlinkFact]
    public void DestinationLinkIsRejectedWithoutChangingItsTarget() {
        using var fixture = new ArchiveFixtures();
        string package = fixture.Package(ArchiveFixtures.StoredCab("file.txt", new byte[] { 1 }));
        string outside = Path.Combine(fixture.Root, "outside");
        Directory.CreateDirectory(outside);
        Directory.CreateSymbolicLink(fixture.Destination, outside);

        Assert.Throws<IOException>(() => ArchiveReader.Extract(package, fixture.Destination));

        Assert.Empty(Directory.EnumerateFileSystemEntries(outside));
        Assert.NotNull(new DirectoryInfo(fixture.Destination).LinkTarget);
        Assert.Empty(Directory.GetDirectories(fixture.Root, ".officeimo-archive-*"));
    }

    [UnixSymlinkTheory]
    [InlineData(false)]
    [InlineData(true)]
    public void LinksIntroducedInsideStagingCannotCreateDirectoriesOutsideIt(bool replaceStagingRoot) {
        using var fixture = new ArchiveFixtures();
        string package = fixture.Package(ArchiveFixtures.StoredCab("nested/new/file.txt", new byte[] { 1 }));
        string outside = Path.Combine(fixture.Root, "outside");
        Directory.CreateDirectory(outside);
        var options = new ArchiveExtractionOptions {
            IncludeFile = _ => {
                string staging = Assert.Single(Directory.GetDirectories(fixture.Root, ".officeimo-archive-*"));
                if (replaceStagingRoot) {
                    Directory.Delete(staging);
                    Directory.CreateSymbolicLink(staging, outside);
                } else {
                    Directory.CreateSymbolicLink(Path.Combine(staging, "nested"), outside);
                }
                return true;
            }
        };

        Assert.Throws<IOException>(() => ArchiveReader.Extract(package, fixture.Destination, options));

        Assert.Empty(Directory.EnumerateFileSystemEntries(outside));
        Assert.False(Directory.Exists(fixture.Destination));
        Assert.Empty(Directory.GetDirectories(fixture.Root, ".officeimo-archive-*"));
    }

    [System.Runtime.InteropServices.DllImport("libc", EntryPoint = "link", SetLastError = true)]
    private static extern int HardLink(string existing, string created);

    private sealed class LinuxFactAttribute : FactAttribute {
        public LinuxFactAttribute() {
            if (!OperatingSystem.IsLinux()) Skip = "Needs a file system that distinguishes case.";
        }
    }

    private sealed class UnixSymlinkFactAttribute : FactAttribute {
        public UnixSymlinkFactAttribute() {
            if (OperatingSystem.IsWindows()) Skip = "Exercises native Unix symbolic links without requiring Windows link privileges.";
        }
    }

    private sealed class UnixSymlinkTheoryAttribute : TheoryAttribute {
        public UnixSymlinkTheoryAttribute() {
            if (OperatingSystem.IsWindows()) Skip = "Exercises native Unix symbolic links without requiring Windows link privileges.";
        }
    }
}
#endif
