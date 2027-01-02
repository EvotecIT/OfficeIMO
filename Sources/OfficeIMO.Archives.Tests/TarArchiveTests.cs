using System.IO.Compression;

namespace OfficeIMO.Archives.Tests;

public sealed class TarArchiveTests {

    [Theory]
    [InlineData(ArchiveCompression.Zstandard, false)]
    [InlineData(ArchiveCompression.Zstandard, true)]
    [InlineData(ArchiveCompression.Lz4, false)]
    [InlineData(ArchiveCompression.Lz4, true)]
    [InlineData(ArchiveCompression.Xz, false)]
    [InlineData(ArchiveCompression.Xz, true)]
    public void FailedEntrySourceDoesNotFinishTheCompressedTar(ArchiveCompression compression, bool opening) {
        using var destination = new MemoryStream();
        using (var writer = new TarArchiveWriter(destination, new() { Compression = compression }, leaveOpen: true)) {
            writer.AddFile("complete.txt", new byte[] { 1 });
            Assert.Throws<IOException>(() => {
                if (opening) writer.Add(ArchiveWriteEntry.File("failed.txt", () => throw new IOException("Cannot open source.")));
                else {
                    using var input = new BrokenTarSource();
                    writer.AddFile("failed.txt", input);
                }
            });
        }
        Assert.True(destination.CanWrite);
        Assert.Throws<OfficeInvalidFileException>(() => ArchiveReader.Open(destination));
    }

    [Theory]
    [InlineData(ArchiveCompression.Zstandard, nameof(ArchiveFormat.TarZstandard))]
    [InlineData(ArchiveCompression.Lz4, nameof(ArchiveFormat.TarLz4))]
    [InlineData(ArchiveCompression.Xz, nameof(ArchiveFormat.TarXz))]
    public void TarPathIsPublishedAfterTheEntrySourceCompletes(ArchiveCompression compression, string formatName) {
        ArchiveFormat format = ArchiveTestFormats.Named(formatName);
        using var fixture = new ArchiveFixtures();
        string destination = fixture.Destination;
        TestArchives.Write(new ArchiveFormat(ArchiveContainer.Tar, compression), destination, new[] {
            ArchiveWriteEntry.File("data.txt", () => {
                Assert.False(File.Exists(destination));
                return new MemoryStream(new byte[] { 42 });
            })
        });
        using var archive = ArchiveReader.Open(destination);
        Assert.Equal(format, archive.Format);
        using var member = archive.OpenRead(0);
        Assert.Equal(42, member.ReadByte());
    }

    private sealed class BrokenTarSource : MemoryStream {
        public override bool CanSeek => false;
        public override int Read(byte[] buffer, int offset, int count) => throw new IOException("Cannot read source.");
    }

    private static readonly string LongPath = "docs/" + new string('d', 120) + "/" + new string('f', 90) + ".txt";
    private static readonly string VeryLongName = "docs/" + new string('n', 160) + ".txt";

    private static ArchiveWriteEntry[] Entries() => ZipArchiveWriterTests.SampleEntries().Concat(new[] {
        ArchiveWriteEntry.File(LongPath, Encoding.UTF8.GetBytes("split into the ustar prefix")),
        ArchiveWriteEntry.File(VeryLongName, Encoding.UTF8.GetBytes("needs a pax path"))
    }).ToArray();

    [Theory]
    [InlineData(ArchiveCompression.Stored, nameof(ArchiveFormat.Tar))]
    [InlineData(ArchiveCompression.GZip, nameof(ArchiveFormat.TarGZip))]
    [InlineData(ArchiveCompression.Zstandard, nameof(ArchiveFormat.TarZstandard))]
    [InlineData(ArchiveCompression.Lz4, nameof(ArchiveFormat.TarLz4))]
    [InlineData(ArchiveCompression.Xz, nameof(ArchiveFormat.TarXz))]
    public void WrittenArchivesRoundTripThroughListingReadingAndExtraction(ArchiveCompression compression, string formatName) {
        ArchiveFormat format = ArchiveTestFormats.Named(formatName);
        byte[] tar = Write(Entries(), new TarArchiveWriterOptions { Compression = compression });
        if (compression == ArchiveCompression.Stored) Assert.Equal(0, tar.Length % 10240);

        var listing = ArchiveFormatReader.ListTar(new MemoryStream(tar));
        Assert.Equal(new[] { "docs", "docs/readme.txt", "docs/zażółć-gęślą-jaźń.txt", "empty.bin", "data/random.bin", LongPath, VeryLongName },
            listing.Select(entry => entry.Name));
        Assert.Equal(ArchiveEntryKind.Directory, listing[0].Kind);
        Assert.Equal(0x1a4, listing[1].Mode);
        Assert.Equal(DateTimeOffset.FromUnixTimeSeconds(0), listing[1].LastWriteTime);

        var files = ArchiveFormatReader.ReadTar(tar);
        Assert.Equal(ZipArchiveWriterTests.Text, files.Single(file => file.RelativePath == "docs/readme.txt").Data);
        Assert.Equal("needs a pax path", Encoding.UTF8.GetString(files.Single(file => file.RelativePath == VeryLongName).Data));

        using var fixture = new ArchiveFixtures();
        var result = ArchiveReader.Extract(fixture.Package(tar), fixture.Destination);
        Assert.Equal(format, result.Format);
        Assert.Equal(6, result.Files.Count);
        Assert.Equal("Zażółć gęślą jaźń.\n", File.ReadAllText(Path.Combine(fixture.Destination, "docs", "zażółć-gęślą-jaźń.txt")));
    }

    [Fact]
    public void EmptyTarXzContainsTheTarEndRecordsInOneXzBlock() {
        byte[] wrapped = Write(Array.Empty<ArchiveWriteEntry>(), new() { Compression = ArchiveCompression.Xz });
        using var plainTar = new MemoryStream();

        XzReadResult result = XzArchive.Decompress(new MemoryStream(wrapped), plainTar);

        Assert.Equal(1, result.BlockCount);
        Assert.Equal(new byte[10240], plainTar.ToArray());
        Assert.Empty(ArchiveFormatReader.ReadTar(wrapped));
        using var inspection = ArchiveReader.Open(new MemoryStream(wrapped));
        Assert.Equal(ArchiveFormat.TarXz, inspection.Format);
    }

    [Fact]
    public void FailedTarXzPathCreationDoesNotPublishOrLeaveStaging() {
        using var fixture = new ArchiveFixtures();
        string destination = Path.Combine(fixture.Root, "payload.tar.xz");
        ArchiveWriteEntry[] entries = {
            ArchiveWriteEntry.File("complete.bin", new byte[65536]),
            ArchiveWriteEntry.File("failed.bin", () => throw new IOException("Cannot open source."))
        };

        Assert.Throws<IOException>(() => TestArchives.Write(ArchiveFormat.TarXz, destination, entries));

        Assert.False(File.Exists(destination));
        Assert.Empty(Directory.EnumerateFileSystemEntries(fixture.Root));
    }

    [Fact]
    public void ShortAsciiNamesUseUstarHeadersOnlyAndLongOrUnicodeNamesAddPaxRecords() {
        byte[] plain = Write(new[] { ArchiveWriteEntry.File("a.txt", new byte[] { 1 }) });
        Assert.Equal((byte)'0', plain[156]);
        Assert.Equal("ustar\000", Encoding.ASCII.GetString(plain, 257, 8));

        byte[] unicode = Write(new[] { ArchiveWriteEntry.File("zażółć.txt", new byte[] { 1 }) });
        Assert.Equal((byte)'x', unicode[156]);
        Assert.Contains("path=zażółć.txt\n", Encoding.UTF8.GetString(unicode, 512, 512));
    }

    [Fact]
    public void DefaultOutputIsByteIdenticalAcrossRunsAndTargets() {
        byte[] tar = Write(Entries());
        byte[] tgz = Write(Entries(), new TarArchiveWriterOptions { Compression = ArchiveCompression.GZip });
        Assert.Equal(tar, Write(Entries()));
        Assert.Equal(tgz, Write(Entries(), new TarArchiveWriterOptions { Compression = ArchiveCompression.GZip }));
        // The same digests are expected from every target framework and operating system.
        Assert.Equal("321a11e0cf250d4a", ZipArchiveWriterTests.Hash(tar));
        Assert.Equal("4b174b865dd32d98", ZipArchiveWriterTests.Hash(tgz));
    }

    [Fact]
    public void GZipTarReadingIsBoundedByTheExpansionLimit() {
        // A small .tar.gz cannot expand into an unbounded TAR stream.
        using var bomb = new MemoryStream();
        using (var writer = GZipArchive.CreateWriter(bomb, leaveOpen: true)) writer.Write(new byte[8 * 1024 * 1024], 0, 8 * 1024 * 1024);
        Assert.Throws<OfficeLimitExceededException>(() => ArchiveFormatReader.ReadTar(bomb.ToArray(),
            new ArchiveMemberReadOptions { MaxExpandedBytes = 1024 * 1024, MaxEntryCount = 10 }));
    }

    [Fact]
    public void GnuLongNamesAndEmptyArchivesAreRead() {
        string name = "dir/" + new string('x', 150);
        byte[] longName = Encoding.UTF8.GetBytes(name + "\0");
        byte[] tar = Build((TarHeader("././@LongLink", 'L', longName.Length, gnu: true), longName),
            (TarHeader(name.Substring(0, 100), '0', 2, gnu: true), new byte[] { 4, 5 }));
        Assert.Equal(name, Assert.Single(ArchiveFormatReader.ReadTar(tar)).RelativePath);
        Assert.Empty(ArchiveFormatReader.ReadTar(new byte[10240]));
        Assert.Empty(ArchiveFormatReader.ReadTar(Write(Array.Empty<ArchiveWriteEntry>(), new TarArchiveWriterOptions { Compression = ArchiveCompression.GZip })));
    }

    [Fact]
    public void GZipMembersAreVerifiedAndConcatenated() {
        byte[] first = GZip(Encoding.ASCII.GetBytes("first "), new GZipWriterOptions { FileName = "report.txt", ModificationTime = DateTimeOffset.FromUnixTimeSeconds(1700000000) });
        byte[] joined = first.Concat(GZip(Encoding.ASCII.GetBytes("second"))).Concat(new byte[16]).ToArray();
        using var output = new MemoryStream();
        GZipReadResult result = GZipArchive.Decompress(new MemoryStream(joined), output);
        Assert.Equal("first second", Encoding.ASCII.GetString(output.ToArray()));
        Assert.Equal(2, result.MemberCount);
        Assert.Equal("report.txt", result.FileName);
        Assert.Equal(DateTimeOffset.FromUnixTimeSeconds(1700000000), result.ModificationTime);
        using (var runtime = new GZipStream(new MemoryStream(first), CompressionMode.Decompress)) {
            using var decoded = new MemoryStream(); runtime.CopyTo(decoded);
            Assert.Equal("first ", Encoding.ASCII.GetString(decoded.ToArray()));
        }

        byte[] badCrc = (byte[])first.Clone(); badCrc[badCrc.Length - 8] ^= 1;
        byte[] badSize = (byte[])first.Clone(); badSize[badSize.Length - 1] ^= 1;
        byte[] trailing = first.Concat(new byte[] { 1 }).ToArray();
        byte[] truncated = first.Take(first.Length - 3).ToArray();
        byte[] reserved = (byte[])first.Clone(); reserved[3] |= 0x20;
        foreach (byte[] bad in new[] { badCrc, badSize, trailing, truncated, reserved })
            Assert.Throws<OfficeInvalidFileException>(() => GZipArchive.Decompress(new MemoryStream(bad), Stream.Null));
    }

    [Fact]
    public void GZipOutputIsBoundedByTheTotalLimitAndChargedAsSelected() {
        byte[] gzip = GZip(Encoding.ASCII.GetBytes("first second"));
        var expanded = Assert.Throws<OfficeLimitExceededException>(() => GZipArchive.Decompress(new MemoryStream(gzip),
            Stream.Null, new ArchiveDecompressionOptions { MaxExpandedBytes = 8 }));
        Assert.Equal(nameof(ArchiveDecompressionOptions.MaxExpandedBytes), expanded.LimitName);
        var budget = new ArchiveOperationBudget(new ArchiveOperationLimits { MaxSelectedBytes = 4 });
        Assert.Throws<OfficeLimitExceededException>(() => GZipArchive.Decompress(new MemoryStream(gzip),
            Stream.Null, new ArchiveDecompressionOptions { OperationBudget = budget }));
    }

    [Fact]
    public void TarAfterAnEmptyGZipMemberIsStillDetectedAsTar() {
        byte[] tar = Write(new[] { ArchiveWriteEntry.File("docs/a.txt", new byte[] { 1, 2, 3 }) });
        byte[] joined = GZip(Array.Empty<byte>()).Concat(GZip(tar)).ToArray();
        using var fixture = new ArchiveFixtures();
        var result = ArchiveReader.Extract(fixture.Package(joined), fixture.Destination);
        Assert.Equal(ArchiveFormat.TarGZip, result.Format);
        Assert.Equal(new byte[] { 1, 2, 3 }, File.ReadAllBytes(Path.Combine(fixture.Destination, "docs", "a.txt")));
    }

    [Fact]
    public void SingleFileGZipExtractsUnderItsStoredOrPackageName() {
        using var fixture = new ArchiveFixtures();
        string named = Path.Combine(fixture.Root, "named.gz");
        // These leading zero blocks resemble an empty TAR until the following file content is decoded.
        byte[] content = new byte[2048].Concat(new byte[] { 1, 2 }).ToArray();
        File.WriteAllBytes(named, GZip(content, new GZipWriterOptions { FileName = "inner.bin" }));
        var result = ArchiveReader.Extract(named, fixture.Destination);
        Assert.Equal(ArchiveFormat.GZip, result.Format);
        Assert.Equal("inner.bin", Assert.Single(result.Files).RelativePath);
        Assert.Equal(content, File.ReadAllBytes(Path.Combine(fixture.Destination, "inner.bin")));

        string unnamed = Path.Combine(fixture.Root, "notes.txt.gz");
        File.WriteAllBytes(unnamed, GZip(new byte[] { 3 }));
        Assert.Equal("notes.txt", Assert.Single(ArchiveReader.Extract(unnamed, Path.Combine(fixture.Root, "second")).Files).RelativePath);

        // The writer stores Latin-1, so these characters are the UTF-8 bytes of "żółć.txt".
        string utf8 = new(Encoding.UTF8.GetBytes("żółć.txt").Select(value => (char)value).ToArray());
        foreach (var (stored, expected) in new[] { ("../evil", "evil"), (@"C:\data\inner.bin", "inner.bin"), (utf8, "żółć.txt"), ("caf\u00e9.txt", "caf\u00e9.txt") }) {
            using var output = new ArchiveFixtures();
            byte[] gzip = GZip(new byte[] { 4 }, new GZipWriterOptions { FileName = stored });
            Assert.Equal(expected, Assert.Single(ArchiveReader.Extract(output.Package(gzip), output.Destination).Files).RelativePath);
        }
    }

    [Theory]
    [InlineData("bsdtar-ustar.tar", nameof(ArchiveFormat.Tar))]
    [InlineData("bsdtar-pax.tar.gz", nameof(ArchiveFormat.TarGZip))]
    [InlineData("python-gnu.tar", nameof(ArchiveFormat.Tar))]
    public void IndependentProducersAreReadAndExtracted(string fixture, string formatName) {
        ArchiveFormat format = ArchiveTestFormats.Named(formatName);
        string path = Path.Combine(AppContext.BaseDirectory, "Fixtures", "IndependentTar", fixture);
        var listing = ArchiveFormatReader.ListTar(File.OpenRead(path));
        var link = listing.Single(entry => entry.Name == "docs/hello-link.txt");
        Assert.Equal(ArchiveEntryKind.SymbolicLink, link.Kind);
        Assert.Equal("hello.txt", link.LinkTarget);
        Assert.Equal(new DateTime(2024, 1, 2), listing.Single(entry => entry.Name == "docs/hello.txt").LastWriteTime!.Value.Date);

        var files = ArchiveFormatReader.ReadTar(File.ReadAllBytes(path));
        Assert.Equal("Hello from an independent TAR producer.\n", Encoding.UTF8.GetString(files.Single(file => file.RelativePath == "docs/hello.txt").Data));
        if (fixture != "bsdtar-ustar.tar") {
            string longPath = "docs/a-very-long-directory-name-that-exceeds-the-classic-one-hundred-byte-ustar-name-field/and-a-nested-file-name.txt";
            Assert.Equal("Long path payload.\n", Encoding.UTF8.GetString(files.Single(file => file.RelativePath == longPath).Data));
        }
        if (fixture == "bsdtar-pax.tar.gz") {
            var polish = files.Single(file => file.RelativePath.Normalize(NormalizationForm.FormC) == "docs/zażółć-gęślą-jaźń.txt");
            Assert.Equal("Polish filename and payload: Zażółć gęślą jaźń.\n", Encoding.UTF8.GetString(polish.Data));
        }
        if (fixture == "python-gnu.tar") Assert.Equal("docs/hello.txt", listing.Single(entry => entry.Kind == ArchiveEntryKind.HardLink).LinkTarget);

        using var output = new ArchiveFixtures();
        var result = ArchiveReader.Extract(path, output.Destination,
            new ArchiveExtractionOptions { IncludeFile = name => !name.Contains("link") });
        Assert.Equal(format, result.Format);
        Assert.Equal(files.Count, result.Files.Count);
    }

    [Fact]
    public void GnuIncrementalDirectoryAndNegativeBase256TimeRetainTheirMeaning() {
        string path = Path.Combine(AppContext.BaseDirectory, "Fixtures", "IndependentTar", "gnu-incremental.tar");
        using var source = File.OpenRead(path);
        var records = ArchiveFormatReader.ListTar(source);
        var directory = Assert.Single(records, entry => entry.Kind == ArchiveEntryKind.Directory);
        Assert.Equal("docs", directory.Name);
        Assert.All(records, entry => Assert.Equal(DateTimeOffset.FromUnixTimeSeconds(-1), entry.LastWriteTime));
        Assert.Equal(new[] { "docs/hello.txt", "docs/zażółć.txt" },
            records.Where(entry => entry.Kind == ArchiveEntryKind.File).Select(entry => entry.Name));
    }

    [Fact]
    public void ExtractsAMacFolderArchiveWithoutTheAttributesOfTheFolderItself() {
        byte[] attributes = { 0, 5, 0x16, 7, 0, 2, 0, 0 }, data = Encoding.UTF8.GetBytes("text");
        byte[] tar = Build((TarHeader("./._.", '0', attributes.Length), attributes), (TarHeader("./", '5', 0), null),
            (TarHeader("./a.txt", '0', data.Length), data));
        string folder = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N"));
        try {
            using (var source = new MemoryStream(tar)) ArchiveReader.Extract(source, folder);
            Assert.Equal("a.txt", Path.GetFileName(Assert.Single(Directory.GetFileSystemEntries(folder))));
            using var archive = ArchiveReader.Open(new MemoryStream(tar));
            Assert.Equal(new string?[] { null, null, "a.txt" }, archive.GetPortablePaths());
        } finally { if (Directory.Exists(folder)) Directory.Delete(folder, true); }
    }

    [Theory]
    [InlineData("gnu-ustar.tar", "docs/hello.txt", "Hello from an independent TAR producer.\n", 0)]
    [InlineData("windows-tar-ustar.tar", "docs/hello.txt", "Hello from an independent TAR producer.\n", 0)]
    [InlineData("gnu-pax.tar", "docs/zażółć.txt", "Polish filename.\n", 123)]
    public void NativeTarProducerPreservesPathPayloadAndTimestamp(string fixture, string name, string expected, int milliseconds) {
        string path = Path.Combine(AppContext.BaseDirectory, "Fixtures", "IndependentTar", fixture);
        using var archive = ArchiveReader.Open(path);
        Assert.Equal(name, Assert.Single(archive.GetPortablePaths()));
        using var source = File.OpenRead(path);
        var entry = Assert.Single(ArchiveFormatReader.ListTar(source));
        Assert.Equal(DateTimeOffset.FromUnixTimeSeconds(1704164645).AddMilliseconds(milliseconds), entry.LastWriteTime);
        using var content = new StreamReader(archive.OpenRead(0), Encoding.UTF8);
        Assert.Equal(expected, content.ReadToEnd());
    }

#if NET8_0_OR_GREATER
    [Fact]
    public void OwnersAreReadFromHeadersAndPaxRecords() {
        string longName = new('u', 40);
        using var tar = new MemoryStream();
        using (var writer = new System.Formats.Tar.TarWriter(tar, leaveOpen: true)) {
            writer.WriteEntry(new System.Formats.Tar.GnuTarEntry(System.Formats.Tar.TarEntryType.RegularFile, "header") {
                UserName = "alice", GroupName = "staff", Uid = 1000, Gid = 100 });
            writer.WriteEntry(new System.Formats.Tar.PaxTarEntry(System.Formats.Tar.TarEntryType.RegularFile, "pax") {
                UserName = longName, GroupName = "staff", Uid = int.MaxValue, Gid = 100 });
        }
        byte[] archive = tar.ToArray();
        Assert.Contains("uname=" + longName, Encoding.ASCII.GetString(archive));
        Assert.Contains("uid=" + int.MaxValue, Encoding.ASCII.GetString(archive));
        tar.Position = 0;

        using var reader = ArchiveReader.Open(tar);
        ArchiveOwner header = reader.Entries[0].Owner!, pax = reader.Entries[1].Owner!;
        Assert.Equal(("alice", "staff", 1000ul, 100ul), (header.UserName, header.GroupName, header.UserId, header.GroupId));
        Assert.Equal((longName, "staff", (ulong)int.MaxValue, 100ul), (pax.UserName, pax.GroupName, pax.UserId, pax.GroupId));

        // An owner id that is not a number is left out, and the member still opens.
        Encoding.ASCII.GetBytes("nobody!\0").CopyTo(archive, 108);
        Encoding.ASCII.GetBytes(new string(' ', 8)).CopyTo(archive, 148);
        int checksum = archive.Take(512).Sum(value => value);
        Encoding.ASCII.GetBytes(Convert.ToString(checksum, 8).PadLeft(6, '0') + "\0 ").CopyTo(archive, 148);
        using var damaged = ArchiveReader.Open(new MemoryStream(archive));
        Assert.Null(damaged.Entries[0].Owner!.UserId);
        Assert.Equal("alice", damaged.Entries[0].Owner!.UserName);
    }
#endif

    [Fact]
    public void IndependentMultiMemberGZipIsConcatenated() {
        using var output = new MemoryStream();
        var result = GZipArchive.Decompress(File.OpenRead(Path.Combine(AppContext.BaseDirectory, "Fixtures", "IndependentTar", "gzip-multimember.gz")), output);
        Assert.Equal("first member\nsecond member\n", Encoding.ASCII.GetString(output.ToArray()));
        Assert.Equal(2, result.MemberCount);
    }

    [Fact]
    public void BinaryPaxValuesAreReadAndSurviveAnEdit() {
        // bsdtar and container tools store extended attributes as raw bytes, newlines included.
        byte[] capability = { 0x01, 0x00, 0x00, 0x02, 0xff, 0x0a, 0x80, 0x00 };
        byte[] record = PaxRecord("SCHILY.xattr.security.capability", capability);
        byte[] records = PaxRecord("hdrcharset", Encoding.ASCII.GetBytes("BINARY")).Concat(PaxRecord("uid", new[] { (byte)'7' })).Concat(record).ToArray();
        using var fixture = new ArchiveFixtures();
        string path = fixture.Package(Build((TarHeader("PaxHeaders/ping", 'x', records.Length), records),
            (TarHeader("ping", '0', 3), Encoding.ASCII.GetBytes("ELF")), (TarHeader("other", '0', 0), null)));

        ArchiveEditor.Update(path, edits => { edits.Rename(0, "bin/ping"); edits.Remove(1); });

        byte[] edited = File.ReadAllBytes(path);
        using ArchiveReader reader = ArchiveReader.Open(path);
        ArchiveEntry entry = Assert.Single(reader.Entries);
        Assert.Equal("bin/ping", entry.Path);
        using Stream content = reader.OpenRead(0);
        Assert.Equal("ELF", new StreamReader(content).ReadToEnd());
        Assert.Equal(record, edited.Skip(512).Take(record.Length));
    }

    [Fact]
    public void LegacyNamesOpenOnlyWithTheirCodePage() {
        byte[] header = TarHeader("caf?.txt", '0', 2), link = TarHeader("lien", '2', 0, "caf?.txt");
        header[3] = 0xe9; link[157 + 3] = 0xe9;
        Checksum(header); Checksum(link);
        byte[] archive = Build((header, Encoding.ASCII.GetBytes("ok")), (link, null), (TarHeader("zażółć", '0', 0), null));

        var refused = Assert.Throws<OfficeInvalidFileException>(() => ArchiveReader.Open(new MemoryStream(archive)));
        Assert.Contains(nameof(ArchiveReaderOptions.TarLegacyCodePage), refused.Message);
        using ArchiveReader reader = ArchiveReader.Open(new MemoryStream(archive), new ArchiveReaderOptions { TarLegacyCodePage = 28591 });
        Assert.Equal(new[] { "café.txt", "lien", "zażółć" }, reader.Entries.Select(entry => entry.Path));
        Assert.Equal("café.txt", reader.Entries[1].LinkTarget);
    }

    [Fact]
    public void OldGnuSparseMembersExpandTheirHoles() {
        // Five data blocks with a hole after each: four are mapped in the header, the fifth in an extension block.
        const int Data = 512, Gap = 2 * Data, Regions = 5;
        byte[] header = TarHeader("sparse.bin", 'S', Regions * Data, gnu: true), extension = new byte[512];
        for (int region = 0; region < Regions; region++) {
            byte[] block = region < 4 ? header : extension;
            int offset = region < 4 ? 386 + region * 24 : 0;
            Octal(block, offset, 12, region * Gap); Octal(block, offset + 12, 12, Data);
        }
        header[482] = 1;
        Octal(header, 483, 12, Regions * Gap);
        Checksum(header);
        byte[] stored = Enumerable.Range(0, Regions * Data).Select(index => (byte)('a' + index / Data)).ToArray();
        byte[] archive = Build((header.Concat(extension).ToArray(), stored),
            (TarHeader("after", '0', 1), new[] { (byte)'!' }));

        using ArchiveReader reader = ArchiveReader.Open(new MemoryStream(archive));
        var expected = new byte[Regions * Gap];
        for (int region = 0; region < Regions; region++) Array.Copy(stored, region * Data, expected, region * Gap, Data);
        using var content = new MemoryStream();
        reader.OpenRead(0).CopyTo(content);
        Assert.Equal(expected, content.ToArray());
        Assert.Equal("after", reader.Entries[1].Path);
    }

    private static byte[] PaxRecord(string key, byte[] value) {
        int body = key.Length + value.Length + 3, length = body + 1 + (body > 8 ? 1 : 0);
        return Encoding.ASCII.GetBytes(length + " " + key + "=").Concat(value).Concat(new[] { (byte)'\n' }).ToArray();
    }

    internal static byte[] Write(IEnumerable<ArchiveWriteEntry> entries, TarArchiveWriterOptions? options = null) {
        using var output = new MemoryStream();
        TestArchives.Write(new ArchiveFormat(ArchiveContainer.Tar, options?.Compression ?? ArchiveCompression.Stored), output, entries, options);
        return output.ToArray();
    }

    private static byte[] GZip(byte[] content, GZipWriterOptions? options = null) {
        using var output = new MemoryStream();
        GZipArchive.Compress(new MemoryStream(content), output, options);
        return output.ToArray();
    }

    internal static byte[] TarHeader(string name, char type, long size, string? link = null, bool gnu = false) {
        var block = new byte[512];
        byte[] nameBytes = Encoding.UTF8.GetBytes(name);
        Array.Copy(nameBytes, block, Math.Min(100, nameBytes.Length));
        Octal(block, 100, 8, 0x1a4); Octal(block, 108, 8, 0); Octal(block, 116, 8, 0);
        Octal(block, 124, 12, size); Octal(block, 136, 12, 1700000000);
        block[156] = (byte)type;
        if (link != null) Encoding.UTF8.GetBytes(link).CopyTo(block, 157);
        Encoding.ASCII.GetBytes(gnu ? "ustar  \0" : "ustar\000").CopyTo(block, 257);
        Checksum(block);
        return block;
    }

    internal static byte[] Build(params (byte[] Header, byte[]? Data)[] members) {
        var output = new MemoryStream();
        foreach (var (header, data) in members) {
            output.Write(header, 0, header.Length);
            if (data == null) continue;
            output.Write(data, 0, data.Length);
            output.Write(new byte[(512 - data.Length % 512) % 512], 0, (512 - data.Length % 512) % 512);
        }
        output.Write(new byte[1024], 0, 1024);
        return output.ToArray();
    }

    private static void Octal(byte[] block, int offset, int length, long value) {
        string text = Convert.ToString(value, 8).PadLeft(length - 1, '0');
        Encoding.ASCII.GetBytes(text).CopyTo(block, offset);
        block[offset + length - 1] = 0;
    }

    private static void Checksum(byte[] block) {
        for (int index = 148; index < 156; index++) block[index] = (byte)' ';
        Octal(block, 148, 7, block.Take(512).Sum(value => (long)value));
    }
}
