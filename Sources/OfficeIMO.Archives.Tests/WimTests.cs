using System.Security.Cryptography;
using System.Text.Json;
using OfficeIMO.Reader;
using OfficeIMO.Reader.Archives;

namespace OfficeIMO.Archives.Tests;

public sealed class WimTests {
    public static TheoryData<string> Profiles => new() {
        "stored", "xpress-4096", "xpress-32768", "xpress-65536", "lzx-verbatim", "lzx-aligned", "lzx-stored-blocks", "lzx-mixed-blocks"
    };

    [Fact]
    public void AnImageWrittenBySevenZipKeepsItsNamesLinksModesAndContent() {
        string path = Fixture("7zip-tree.wim");
        using var manifest = JsonDocument.Parse(File.ReadAllText(Fixture("manifest.json")));
        JsonElement fixture = manifest.RootElement.GetProperty("7zip-tree.wim");
        Assert.Equal(fixture.GetProperty("sha256").GetString(), Sha256(File.ReadAllBytes(path)));

        using var archive = ArchiveReader.Open(path);
        Assert.Equal(ArchiveFormat.Wim, archive.Format);
        var members = fixture.GetProperty("members").EnumerateObject().ToDictionary(member => member.Name, member => member.Value);
        Assert.Equal(members.Keys.OrderBy(name => name, StringComparer.Ordinal), archive.Entries.Select(entry => entry.Path).OrderBy(name => name, StringComparer.Ordinal));
        foreach (ArchiveEntry entry in archive.Entries) {
            JsonElement expected = members[entry.Path];
            Assert.Equal(expected.GetProperty("kind").GetString(), entry.Kind.ToString());
            Assert.Equal(expected.TryGetProperty("target", out var target) ? target.GetString() : null, entry.LinkTarget);
            Assert.Equal(fixture.GetProperty("modified").GetDateTimeOffset(), entry.LastWriteTime);
            if (entry.Kind != ArchiveEntryKind.File) continue;
            Assert.Equal(expected.GetProperty("sha256").GetString(), Sha256(Read(archive, entry)));
            Assert.Equal(expected.GetProperty("mode").GetString(), Convert.ToString(entry.UnixMode!.Value, 8));
        }
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder().AddPlainTextHandlers().AddArchiveHandler().Build();
        Assert.Contains(reader.Enumerate(path), chunk => chunk.Text.Contains("Windows imaging files hold images."));
    }

    [Theory]
    [MemberData(nameof(Profiles))]
    public void EveryCompressionReturnsTheStoredFiles(string profile) {
        Dictionary<string, byte[]> files = Files();
        WimBuilder builder = Builder(profile);
        builder.Images.Add(files.Select(file => new WimNode(file.Key, file.Value)).ToArray());

        using var archive = ArchiveReader.Open(new MemoryStream(builder.Build()));

        Assert.Equal(files.Keys, archive.Entries.Select(entry => entry.Path));
        foreach (ArchiveEntry entry in archive.Entries) Assert.Equal(files[entry.Path], Read(archive, entry));
        Assert.Equal(builder.Compression, archive.Entries[0].Compression);
        Assert.All(archive.Verify().Members, member => Assert.Equal(ArchiveVerificationStatus.Verified, member.Status));
    }

    [Fact]
    public void SeveralImagesAreNumberedFoldersWithLinksAndNamedStreamsReported() {
        byte[] shared = Encoding.UTF8.GetBytes("shared"), zone = Encoding.UTF8.GetBytes("[ZoneTransfer]");
        var builder = new WimBuilder { Compression = ArchiveCompression.Xpress };
        builder.Images.Add(new[] {
            new WimNode("a.txt", shared) { LinkId = 7, Streams = new[] { ("Zone.Identifier", zone) } },
            WimNode.Folder("sub", new WimNode("b.txt", shared) { LinkId = 7 }),
            WimNode.Link("link", @"sub\b.txt"), WimNode.Link("junction", @"\??\C:\Windows", junction: true),
            WimNode.Link("share", @"\??\UNC\server\files"), WimNode.Link("volume", @"\??\Volume{1}\", junction: true)
        });
        builder.Images.Add(new[] { new WimNode("a.txt", shared) });
        byte[] wim = builder.Build();

        using var archive = ArchiveReader.Open(new MemoryStream(wim));

        Assert.Equal(new (string, ArchiveEntryKind, string?, ArchiveLinkKind?)[] {
            ("1/", ArchiveEntryKind.Directory, null, null), ("1/a.txt", ArchiveEntryKind.File, null, null),
            ("1/a.txt:Zone.Identifier", ArchiveEntryKind.File, null, null), ("1/sub/", ArchiveEntryKind.Directory, null, null),
            ("1/link", ArchiveEntryKind.SymbolicLink, @"sub\b.txt", ArchiveLinkKind.WindowsSymbolicLink),
            ("1/junction", ArchiveEntryKind.SymbolicLink, @"C:\Windows", ArchiveLinkKind.WindowsJunction),
            ("1/share", ArchiveEntryKind.SymbolicLink, @"\\server\files", ArchiveLinkKind.WindowsSymbolicLink),
            ("1/volume", ArchiveEntryKind.SymbolicLink, @"\\?\Volume{1}\", ArchiveLinkKind.WindowsJunction),
            ("1/sub/b.txt", ArchiveEntryKind.HardLink, "1/a.txt", ArchiveLinkKind.HardLink),
            ("2/", ArchiveEntryKind.Directory, null, null), ("2/a.txt", ArchiveEntryKind.File, null, null)
        }, archive.Entries.Select(entry => (entry.Path, entry.Kind, entry.LinkTarget, entry.LinkKind)));
        ArchiveEntry stream = archive.Entries[2];
        Assert.True(stream.IsAssociatedFile);
        Assert.Equal(zone, Read(archive, stream));
        ArchiveEntry file = archive.Entries[1];
        Assert.Equal(new DateTimeOffset(2024, 5, 6, 7, 8, 9, TimeSpan.Zero), file.LastWriteTime);
        Assert.Equal((file.LastWriteTime!.Value.AddSeconds(-2), file.LastWriteTime.Value.AddSeconds(2)), (file.CreationTime!.Value, file.LastAccessTime!.Value));

        string destination = Path.Combine(Path.GetTempPath(), "officeimo-wim-" + Guid.NewGuid().ToString("N"));
        try {
            Assert.Throws<NotSupportedException>(() => ArchiveReader.Extract(new MemoryStream(wim), destination));
            ArchiveReader.Extract(new MemoryStream(wim), destination, new ArchiveExtractionOptions { Links = ArchiveExtractionLink.Skip });
            Assert.Equal(new[] { "1/a.txt", "2/a.txt" }, Directory.GetFiles(destination, "*", SearchOption.AllDirectories)
                .Select(name => name.Substring(destination.Length + 1).Replace('\\', '/')).OrderBy(name => name, StringComparer.Ordinal));
        } finally {
            if (Directory.Exists(destination)) Directory.Delete(destination, recursive: true);
        }
    }

    [Fact]
    public void ASplitSetOpensFromAllOfItsPartsInOrder() {
        var files = Enumerable.Range(1, 5).ToDictionary(index => "f" + index, index => Content(40_000, (random, at) => (byte)(random.Next(4) * index + at % 3)));
        var builder = new WimBuilder { Compression = ArchiveCompression.Lzx, Parts = 3 };
        builder.Images.Add(files.Select(file => new WimNode(file.Key, file.Value)).ToArray());
        Stream[] parts = builder.BuildParts().Select(part => (Stream)new MemoryStream(part)).ToArray();

        using (var archive = ArchiveReader.Open(parts))
            Assert.All(archive.Entries, entry => Assert.Equal(files[entry.Path], Read(archive, entry)));

        foreach (Stream part in parts) part.Position = 0;
        Assert.Contains("3 parts", Assert.Throws<NotSupportedException>(() => ArchiveReader.Open(parts[0])).Message);
        Assert.Throws<OfficeInvalidFileException>(() => ArchiveReader.Open(new[] { parts[0], parts[2], parts[1] }));
    }

    [Theory]
    [InlineData(ArchiveCompression.Xpress)]
    [InlineData(ArchiveCompression.Lzx)]
    public void ChunksAndImageFoldersObserveTheConfiguredLimits(ArchiveCompression compression) {
        var builder = new WimBuilder { Compression = compression };
        builder.Images.Add(new[] { new WimNode("a", new byte[] { 1 }) });
        builder.Images.Add(Array.Empty<WimNode>());
        byte[] wim = builder.Build();

        Assert.Equal(nameof(ArchiveReaderOptions.MaxWindowBytes), Assert.Throws<OfficeLimitExceededException>(() =>
            ArchiveReader.Open(new MemoryStream(wim), new ArchiveReaderOptions { MaxWindowBytes = 2048 })).LimitName);
        Assert.Equal(nameof(ArchiveReaderOptions.MaxPathLength), Assert.Throws<OfficeLimitExceededException>(() =>
            ArchiveReader.Open(new MemoryStream(wim), new ArchiveReaderOptions { MaxPathLength = 1 })).LimitName);
    }

    [Fact]
    public void ADirectoryLinkIsMeasuredWithoutATrailingSlash() {
        var builder = new WimBuilder();
        builder.Images.Add(new[] { WimNode.Link("link", "a", directory: true) });

        using var archive = ArchiveReader.Open(new MemoryStream(builder.Build()), new ArchiveReaderOptions { MaxPathLength = 4 });

        Assert.Equal("link", Assert.Single(archive.Entries).Path);
    }

    [Fact]
    public void AFolderWithOtherReparseDataIsSpecialAndItsFilesAreListed() {
        var builder = new WimBuilder();
        builder.Images.Add(new[] {
            new WimNode("cloud", new byte[] { 1 }, new WimNode("a", new byte[] { 2 })) { Attributes = 0x410, ReparseTag = 0x9000001A }
        });

        using var archive = ArchiveReader.Open(new MemoryStream(builder.Build()));

        Assert.Equal(new[] { ("cloud", ArchiveEntryKind.Special), ("cloud/a", ArchiveEntryKind.File) },
            archive.Entries.Select(entry => (entry.Path, entry.Kind)));
        Assert.Equal(new byte[] { 2 }, Read(archive, archive.Entries[1]));
    }

    [Theory]
    [InlineData(@"\??\")]
    [InlineData(@"\??\UNC\")]
    public void ALinkWithoutATargetIsCorrupt(string target) {
        var builder = new WimBuilder();
        builder.Images.Add(new[] { WimNode.Link("link", target) });

        Assert.Throws<OfficeInvalidFileException>(() => ArchiveReader.Open(new MemoryStream(builder.Build())));
    }

    [Fact]
    public void RecoveryKeepsRelativeLinksAndReportsAbsoluteWindowsTargets() {
        var builder = new WimBuilder { Compression = ArchiveCompression.Xpress };
        builder.Images.Add(new[] {
            WimNode.Folder("sub", new WimNode("b.txt", Encoding.UTF8.GetBytes("content"))),
            WimNode.Link("link", @"sub\b.txt"), WimNode.Link("junction", @"\??\C:\Windows", junction: true)
        });
        using var output = new MemoryStream();

        ArchiveRecoveryResult result = ArchiveRecovery.Recover(new MemoryStream(builder.Build()), output);

        Assert.Equal("junction", Assert.Single(result.SkippedMembers).Path);
        output.Position = 0;
        using (var repaired = ArchiveReader.Open(new MemoryStream(output.ToArray())))
            Assert.Equal(ArchiveEntryKind.SymbolicLink, repaired.Entries.Single(entry => entry.Path == "link").Kind);
        // A ZIP stores the target as the content of the link.
        using var zip = new System.IO.Compression.ZipArchive(output);
        using var target = new StreamReader(zip.GetEntry("link")!.Open());
        Assert.Equal("sub/b.txt", target.ReadToEnd());
    }

    [Fact]
    public void OpeningDecodesOnlyMetadataAndADamagedFileFailsItsChecksumAlone() {
        byte[] first = Content(50_000, (random, _) => (byte)random.Next(256)), second = Encoding.UTF8.GetBytes("intact");
        var builder = new WimBuilder { Compression = ArchiveCompression.Lzx };
        builder.Images.Add(new[] { new WimNode("damaged", first), new WimNode("intact", second) });
        byte[] wim = builder.Build();
        wim[208 + 4 + 100] ^= 1;

        using var archive = ArchiveReader.Open(new MemoryStream(wim));

        Assert.Throws<OfficeInvalidFileException>(() => Read(archive, archive.Entries[0]));
        Assert.Equal(second, Read(archive, archive.Entries[1]));
        Assert.Equal(new[] { ArchiveVerificationStatus.Invalid, ArchiveVerificationStatus.Verified }, archive.Verify().Members.Select(member => member.Status));
        Assert.Equal(ArchiveIntegrityChecks.Structure | ArchiveIntegrityChecks.Digest, archive.Verify().Members[1].IntegrityChecks);
    }

    [Theory]
    [InlineData(0x08, 64, 4)] // header size
    [InlineData(0x2C, 5, 4)] // more images than metadata resources
    [InlineData(0x30, 51, 4)] // a lookup table that is not whole entries
    [InlineData(0x38, long.MaxValue, 8)] // lookup table offset
    [InlineData(0x40, long.MaxValue, 8)] // lookup table size
    public void HostileHeadersAreCorruptFiles(int offset, long value, int length) {
        byte[] wim = Small();
        Buffer.BlockCopy(BitConverter.GetBytes(value), 0, wim, offset, length);
        Assert.Throws<OfficeInvalidFileException>(() => ArchiveReader.Open(new MemoryStream(wim)));
    }

    [Theory]
    [InlineData(16, 0L)] // the root's children start at the first metadata byte
    [InlineData(16, long.MaxValue)]
    [InlineData(16, -8L)]
    [InlineData(0, 1L)]
    [InlineData(0, long.MaxValue)]
    public void HostileDirectoryEntriesNeverEscapeTheMetadata(int field, long value) {
        // The metadata of an uncompressed image is stored as it is; its root entry follows an eight-byte security block.
        byte[] wim = Small();
        int lookup = BitConverter.ToInt32(wim, 0x38), image = lookup + 50, metadata = BitConverter.ToInt32(wim, image + 8);
        Buffer.BlockCopy(BitConverter.GetBytes(value), 0, wim, metadata + 8 + field, 8);
        using (var sha = SHA1.Create()) sha.ComputeHash(wim, metadata, BitConverter.ToInt32(wim, image + 16)).CopyTo(wim, image + 30);
        if (field == 16 && value == 0) {
            // No subdirectory offset means an empty directory.
            using var empty = ArchiveReader.Open(new MemoryStream(wim));
            Assert.Empty(empty.Entries);
        } else Assert.Throws<OfficeInvalidFileException>(() => ArchiveReader.Open(new MemoryStream(wim)));
    }

    [Theory]
    [InlineData(0x10, 0x80002, "LZMS")]
    [InlineData(0x0C, 0xE00, "ESD")]
    [InlineData(0x10, 0x100002, "0x100002")]
    public void UnsupportedProfilesSaySo(int offset, int value, string expected) {
        byte[] wim = Small();
        Buffer.BlockCopy(BitConverter.GetBytes(value), 0, wim, offset, 4);
        Assert.Contains(expected, Assert.Throws<NotSupportedException>(() => ArchiveReader.Open(new MemoryStream(wim))).Message);
    }

    [Fact]
    public void ResourceSizesAreHeldToTheReaderLimits() {
        byte[] wim = Small();
        Assert.Throws<OfficeLimitExceededException>(() => ArchiveReader.Open(new MemoryStream(wim), new ArchiveReaderOptions { MaxMetadataBytes = 300 }));
        using (var listed = ArchiveReader.Open(new MemoryStream(wim), new ArchiveReaderOptions { MaxEntryBytes = 10 }))
            Assert.Throws<OfficeLimitExceededException>(() => listed.ReadFiles());
        Assert.Throws<OfficeLimitExceededException>(() => ArchiveReader.Open(new MemoryStream(wim), new ArchiveReaderOptions { MaxPathLength = 3 }));
    }

    private static byte[] Small() {
        var builder = new WimBuilder();
        builder.Images.Add(new[] { new WimNode("file.txt", Encoding.UTF8.GetBytes("some content")) });
        return builder.Build();
    }

    /// <summary>Text spans several chunks, calls exercises the E8 translation in each chunk, and random chunks do not shrink.</summary>
    internal static Dictionary<string, byte[]> Files() => new() {
        ["text"] = Content(150_001, (random, index) => (byte)"the quick brown fox "[(index * 7 + random.Next(3)) % 20]),
        ["calls"] = Calls(100_000), ["random"] = Content(70_000, (random, _) => (byte)random.Next(256)),
        ["zeros"] = new byte[131_072], ["byte"] = new byte[] { 42 }, ["empty"] = Array.Empty<byte>()
    };

    internal static WimBuilder Builder(string profile) {
        if (profile == "stored") return new WimBuilder();
        if (profile.StartsWith("xpress-", StringComparison.Ordinal))
            return new WimBuilder { Compression = ArchiveCompression.Xpress, ChunkSize = int.Parse(profile.Substring(7)) };
        var (blockSize, types) = profile switch {
            "lzx-verbatim" => (32768, new[] { 1 }), "lzx-aligned" => (32768, new[] { 2 }),
            // Odd-sized uncompressed blocks between compressed ones cover padding and the repeated offsets they carry.
            "lzx-stored-blocks" => (5001, new[] { 1, 3, 1 }), _ => (9000, new[] { 2, 1, 1, 2 })
        };
        return new WimBuilder { Compression = ArchiveCompression.Lzx, Encoder = chunk => WimEncoders.Lzx(chunk, blockSize, types) };
    }

    private static byte[] Content(int length, Func<Random, int, byte> next) {
        var random = new Random(length);
        return Enumerable.Range(0, length).Select(index => next(random, index)).ToArray();
    }

    /// <summary>Compressible data with call instructions whose targets fall on every side of the translated range.</summary>
    private static byte[] Calls(int length) {
        var random = new Random(8);
        var data = new byte[length];
        for (int at = 0; at + 5 <= length; at += random.Next(5, 60)) {
            data[at] = 0xE8;
            int target = random.Next(4) switch { 0 => random.Next(12_000_000), 1 => 12_000_000 + random.Next(-40_000, 40_000), 2 => -random.Next(40_000), _ => random.Next() };
            BitConverter.GetBytes(target).CopyTo(data, at + 1);
        }
        return data;
    }

    private static byte[] Read(ArchiveReader archive, ArchiveEntry entry) {
        using Stream content = archive.OpenRead(entry.Ordinal);
        using var output = new MemoryStream();
        content.CopyTo(output);
        return output.ToArray();
    }

    private static string Fixture(string name) => Path.Combine(AppContext.BaseDirectory, "Fixtures", "Wim", name);
    private static string Sha256(byte[] data) { using var sha = SHA256.Create(); return BitConverter.ToString(sha.ComputeHash(data)).Replace("-", "").ToLowerInvariant(); }
}
