namespace OfficeIMO.Archives.Tests;

public sealed class ArchiveLinkTests {
    private const int SetuidTool = 0x9ED; // setuid plus rwxr-xr-x

    public static TheoryData<string> LinkFormats => new() { "tar", "zip", "7z", "cpio", "iso" };

    [Theory]
    [MemberData(nameof(LinkFormats))]
    public void WritersStoreUnixModesAndSymbolicLinksThatExtractionRecreates(string format) {
        using var fixture = new ArchiveFixtures();
        string archive = Path.Combine(fixture.Root, "links." + format);
        TestArchives.Write(Format(format), archive, new[] {
            ArchiveWriteEntry.Directory("bin"),
            ArchiveWriteEntry.File("bin/tool", Encoding.ASCII.GetBytes("#!/bin/sh\n"), unixMode: SetuidTool),
            ArchiveWriteEntry.SymbolicLink("bin/latest", "tool")
        });

        using (ArchiveReader reader = ArchiveReader.Open(archive)) {
            Assert.Equal(SetuidTool, reader.Entries.Single(entry => entry.AuthoredPath == "bin/tool").UnixMode);
            Assert.Equal(ArchiveEntryKind.SymbolicLink, reader.Entries.Single(entry => entry.AuthoredPath == "bin/latest").Kind);
        }
        Assert.Throws<NotSupportedException>(() => ArchiveReader.Extract(archive, fixture.Destination));
        Assert.False(Directory.Exists(fixture.Destination));

#if NET6_0_OR_GREATER
        if (OperatingSystem.IsWindows()) return;
        var result = ArchiveReader.Extract(archive, fixture.Destination, new ArchiveExtractionOptions {
            Links = ArchiveExtractionLink.Create, UnixPermissions = ArchiveExtractionPermission.All
        });
        Assert.Equal(new[] { "bin/latest" }, result.Links);
        string link = Path.Combine(fixture.Destination, "bin", "latest");
        Assert.Equal("tool", new FileInfo(link).LinkTarget);
        Assert.Equal("#!/bin/sh\n", File.ReadAllText(link));
        // The permission bits arrive; setuid never does.
        Assert.Equal((UnixFileMode)0x1ED, File.GetUnixFileMode(Path.Combine(fixture.Destination, "bin", "tool")));
#endif
    }

    [Theory]
    [InlineData("original.txt")]
    [InlineData("cafe\u0301.txt")] // decomposed, as macOS writes names
    public void TarHardLinksNameEarlierFilesAndShareTheirContent(string original) {
        using var fixture = new ArchiveFixtures();
        string archive = Path.Combine(fixture.Root, "hard.tar");
        Assert.Throws<ArgumentException>(() => TestArchives.Write(ArchiveFormat.Tar, new MemoryStream(),
            new[] { ArchiveWriteEntry.HardLink("copy.txt", "original.txt") }));
        TestArchives.Write(ArchiveFormat.Tar, archive, new[] {
            ArchiveWriteEntry.File(original, new byte[] { 1 }),
            ArchiveWriteEntry.HardLink("copy.txt", original)
        });
        var result = ArchiveReader.Extract(archive, fixture.Destination, new ArchiveExtractionOptions { Links = ArchiveExtractionLink.Create });

        Assert.Equal(new[] { "copy.txt" }, result.Links);
        File.WriteAllBytes(Path.Combine(fixture.Destination, original), new byte[] { 2 });
        Assert.Equal(new byte[] { 2 }, File.ReadAllBytes(Path.Combine(fixture.Destination, "copy.txt")));
    }

#if NET6_0_OR_GREATER
    [Fact]
    public void DiskSourcesRecordTheModesOfLooseFilesAndTheNamedFolder() {
        if (OperatingSystem.IsWindows()) return;
        using var fixture = new ArchiveFixtures();
        string folder = Directory.CreateDirectory(Path.Combine(fixture.Root, "app")).FullName;
        string script = Path.Combine(folder, "run.sh"), loose = Path.Combine(fixture.Root, "tool.sh");
        File.WriteAllText(script, "#!/bin/sh\n");
        File.WriteAllText(loose, "#!/bin/sh\n");
        File.SetUnixFileMode(script, (UnixFileMode)0x1ED); // rwxr-xr-x
        File.SetUnixFileMode(loose, (UnixFileMode)0x1E8); // rwxr-x---
        File.SetUnixFileMode(folder, (UnixFileMode)0x1C0); // rwx------
        string archive = Path.Combine(fixture.Root, "modes.tar");
        TestArchives.Write(ArchiveFormat.Tar, archive, ArchiveWriteEntry.FromDirectory(folder, preserveUnixPermissions: true,
            archiveDirectory: "app").Append(ArchiveWriteEntry.FromFile(loose, preserveUnixPermissions: true)));

        using ArchiveReader reader = ArchiveReader.Open(archive);
        int? Mode(string path) => reader.Entries.Single(entry => entry.AuthoredPath?.TrimEnd('/') == path).UnixMode & 0xFFF;
        Assert.Equal(0x1C0, Mode("app"));
        Assert.Equal(0x1ED, Mode("app/run.sh"));
        Assert.Equal(0x1E8, Mode("tool.sh"));
    }

    [Fact]
    public void SymbolicLinkTargetsUseTheSeparatorsTheyWereCheckedWith() {
        if (OperatingSystem.IsWindows()) return;
        using var fixture = new ArchiveFixtures();
        string archive = Path.Combine(fixture.Root, "backslash.tar");
        TestArchives.Write(ArchiveFormat.Tar, archive, new[] {
            ArchiveWriteEntry.File("sub/file.txt", Encoding.ASCII.GetBytes("inside")),
            ArchiveWriteEntry.SymbolicLink("alias", "sub\\file.txt")
        });
        ArchiveReader.Extract(archive, fixture.Destination, new ArchiveExtractionOptions { Links = ArchiveExtractionLink.Create });

        string link = Path.Combine(fixture.Destination, "alias");
        Assert.Equal("sub/file.txt", new FileInfo(link).LinkTarget);
        Assert.Equal("inside", File.ReadAllText(link));
    }
#endif

    [Fact]
    public void EditingATarKeepsModesAndLinks() {
        using var fixture = new ArchiveFixtures();
        string archive = Path.Combine(fixture.Root, "edit.tar");
        TestArchives.Write(ArchiveFormat.Tar, archive, new[] {
            ArchiveWriteEntry.Directory("bin", unixMode: 0x1C0),
            ArchiveWriteEntry.File("bin/tool", new byte[] { 1 }, unixMode: 0x1ED),
            ArchiveWriteEntry.HardLink("bin/tool-copy", "bin/tool"),
            ArchiveWriteEntry.SymbolicLink("tool", "bin/tool"),
            ArchiveWriteEntry.File("drop.txt", new byte[] { 2 })
        });

        ArchiveEditor.Update(archive, edits => edits.Remove(4));

        using ArchiveReader reader = ArchiveReader.Open(archive);
        Assert.Equal(new[] { "bin", "bin/tool", "bin/tool-copy", "tool" }, reader.Entries.Select(entry => entry.Path));
        Assert.Equal(0x1C0, reader.Entries[0].UnixMode & 0xFFF);
        Assert.Equal(0x1ED, reader.Entries[1].UnixMode & 0xFFF);
        Assert.Equal((ArchiveEntryKind.HardLink, "bin/tool"), (reader.Entries[2].Kind, reader.Entries[2].LinkTarget));
        Assert.Equal((ArchiveEntryKind.SymbolicLink, "bin/tool"), (reader.Entries[3].Kind, reader.Entries[3].LinkTarget));
    }

    [Fact]
    public void SkippedLinksAreLeftOutOfTheResult() {
        using var fixture = new ArchiveFixtures();
        string archive = Path.Combine(fixture.Root, "skip.tar");
        TestArchives.Write(ArchiveFormat.Tar, archive, new[] {
            ArchiveWriteEntry.File("a.txt", new byte[] { 1 }),
            ArchiveWriteEntry.SymbolicLink("outside", "/etc/passwd")
        });
        var result = ArchiveReader.Extract(archive, fixture.Destination, new ArchiveExtractionOptions { Links = ArchiveExtractionLink.Skip });

        Assert.Equal(new[] { "a.txt" }, result.Files.Select(file => file.RelativePath));
        Assert.Empty(result.Links);
        Assert.Equal(new[] { "a.txt" }, Directory.GetFileSystemEntries(fixture.Destination).Select(Path.GetFileName));
    }

    [Theory]
    [InlineData("/etc/passwd")]
    [InlineData("C:/Windows")]
    [InlineData("../outside")]
    [InlineData("docs/../../outside")]
    [InlineData("hop/../a.txt")]
    public void LinksThatCouldLeaveTheDestinationFailBeforePublication(string target) {
        using var fixture = new ArchiveFixtures();
        string archive = Path.Combine(fixture.Root, "escape.tar");
        TestArchives.Write(ArchiveFormat.Tar, archive, new[] {
            ArchiveWriteEntry.File("a.txt", new byte[] { 1 }),
            ArchiveWriteEntry.SymbolicLink("hop", "a.txt"),
            ArchiveWriteEntry.SymbolicLink("link", target)
        });

        Assert.Throws<IOException>(() => ArchiveReader.Extract(archive, fixture.Destination,
            new ArchiveExtractionOptions { Links = ArchiveExtractionLink.Create }));
        Assert.False(Directory.Exists(fixture.Destination));
    }

    [Fact]
    public void MergedHardLinksMustNameAFileTheMergeWrites() {
        using var fixture = new ArchiveFixtures();
        string archive = Path.Combine(fixture.Root, "merge.tar");
        TestArchives.Write(ArchiveFormat.Tar, archive, new[] {
            ArchiveWriteEntry.File("a.txt", new byte[] { 1 }),
            ArchiveWriteEntry.File("c.txt", new byte[] { 3 }),
            ArchiveWriteEntry.HardLink("b.txt", "a.txt")
        });
        Directory.CreateDirectory(fixture.Destination);
        File.WriteAllBytes(Path.Combine(fixture.Destination, "a.txt"), new byte[] { 9 });

        // Skip keeps the existing a.txt, so b.txt could not link to the archived one; nothing is merged.
        Assert.Throws<IOException>(() => ArchiveReader.Extract(archive, fixture.Destination, new ArchiveExtractionOptions {
            Links = ArchiveExtractionLink.Create, FileConflict = ArchiveExtractionConflict.Skip
        }));
        Assert.Equal(new[] { "a.txt" }, Directory.GetFileSystemEntries(fixture.Destination).Select(Path.GetFileName));
    }

#if NET6_0_OR_GREATER
    [Theory]
    [InlineData("alias", "jump/../victim")]
    [InlineData("jump/new/alias", "x")]
    public void MergedLinksCannotPassThroughALinkAlreadyInTheDestination(string path, string target) {
        if (OperatingSystem.IsWindows()) return;
        using var fixture = new ArchiveFixtures();
        string outside = Directory.CreateDirectory(Path.Combine(fixture.Root, "outside")).FullName;
        Directory.CreateDirectory(fixture.Destination);
        File.WriteAllBytes(Path.Combine(fixture.Destination, "keep.txt"), new byte[] { 1 });
        Directory.CreateSymbolicLink(Path.Combine(fixture.Destination, "jump"), outside);
        string archive = Path.Combine(fixture.Root, "merge.tar");
        TestArchives.Write(ArchiveFormat.Tar, archive, new[] {
            ArchiveWriteEntry.File("new.txt", new byte[] { 2 }),
            ArchiveWriteEntry.SymbolicLink(path, target)
        });

        Assert.Throws<IOException>(() => ArchiveReader.Extract(archive, fixture.Destination, new ArchiveExtractionOptions {
            Links = ArchiveExtractionLink.Create, FileConflict = ArchiveExtractionConflict.Skip
        }));
        Assert.False(File.Exists(Path.Combine(fixture.Destination, "new.txt")));
        Assert.Empty(Directory.GetFileSystemEntries(outside));
    }
#endif

    [Fact]
    public void MergedLinksCannotLandOnAnExistingFolder() {
        using var fixture = new ArchiveFixtures();
        Directory.CreateDirectory(Path.Combine(fixture.Destination, "alias"));
        string archive = Path.Combine(fixture.Root, "merge.tar");
        TestArchives.Write(ArchiveFormat.Tar, archive, new[] {
            ArchiveWriteEntry.File("new.txt", new byte[] { 2 }),
            ArchiveWriteEntry.SymbolicLink("alias", "new.txt")
        });

        Assert.Throws<IOException>(() => ArchiveReader.Extract(archive, fixture.Destination, new ArchiveExtractionOptions {
            Links = ArchiveExtractionLink.Create, FileConflict = ArchiveExtractionConflict.Overwrite
        }));
        Assert.False(File.Exists(Path.Combine(fixture.Destination, "new.txt")));
    }

    [Theory]
    [InlineData("cab", false)]
    [InlineData("ar", false)]
    [InlineData("cpio", true)]
    public void FormatsWithoutALinkKindRefuseItInAddWithoutWritingAPartialArchive(string format, bool hard) {
        using var output = new MemoryStream();
        using (ArchiveWriter writer = ArchiveWriter.Create(output, Format(format), new ArchiveWriterOptions { LeaveOpen = true })) {
            writer.Add(ArchiveWriteEntry.File("kept.txt", new byte[] { 1 }));
            Assert.Throws<NotSupportedException>(() => writer.Add(hard
                ? ArchiveWriteEntry.HardLink("link", "kept.txt")
                : ArchiveWriteEntry.SymbolicLink("link", "target")));
        }
        Assert.Equal(0, output.Length);
    }

    private static ArchiveFormat Format(string name) => name switch {
        "tar" => ArchiveFormat.Tar,
        "zip" => ArchiveFormat.Zip,
        "7z" => ArchiveFormat.SevenZip,
        "cpio" => ArchiveFormat.Cpio,
        "iso" => ArchiveFormat.Iso9660,
        "cab" => ArchiveFormat.Cab,
        _ => ArchiveFormat.Ar
    };
}
