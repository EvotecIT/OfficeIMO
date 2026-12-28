using System.Text.Json;
using OfficeIMO.Reader;
using OfficeIMO.Reader.Archives;

namespace OfficeIMO.Archives.Tests;

public sealed class XarTests {
    private static readonly byte[] Info = Encoding.UTF8.GetBytes("<pkg-info/>");

    // manifest.json holds what pkgutil --expand-full and xar -x made of the same files.
    [Theory]
    [InlineData("tree-gzip.xar", "Xar")]
    [InlineData("tree-bzip2.xar", "Xar")]
    [InlineData("tools.pkg", "Pkg")]
    [InlineData("product.pkg", "Pkg")]
    public async Task ArchivesMadeByTheMacToolsMatchWhatThoseToolsExpand(string name, string format) {
        string path = Fixture(name);
        using JsonDocument manifest = JsonDocument.Parse(File.ReadAllText(Fixture("manifest.json")));
        JsonElement fixture = manifest.RootElement.GetProperty(name);
        Assert.Equal(fixture.GetProperty("sha256").GetString(), XarBuilder.Hash(File.ReadAllBytes(path)));
        var expected = fixture.GetProperty("members").EnumerateObject().ToDictionary(member => member.Name, member => member.Value);
        var options = new ArchiveReaderOptions { OpenPackagesAsInstalledFiles = true };

        using var source = File.OpenRead(path);
        using var archive = await ArchiveReader.OpenAsync(source, options);
        Assert.Equal(ArchiveFormat.Parse(format), archive.Format);
        ArchiveEntry[] members = archive.Entries.Where(entry => !entry.IsAssociatedFile && entry.Path != ".").ToArray();
        Assert.Equal(expected.Keys.OrderBy(key => key, StringComparer.Ordinal), members.Select(entry => entry.Path).OrderBy(key => key, StringComparer.Ordinal));
        foreach (ArchiveEntry entry in members) {
            JsonElement member = expected[entry.Path];
            // The tools expand a hard link to a second name of the same file.
            ArchiveEntry file = entry.Kind == ArchiveEntryKind.HardLink ? archive.Entries.Single(source => source.RawName == entry.LinkTarget) : entry;
            Assert.Equal(member.GetProperty("kind").GetString(), file.Kind.ToString());
            Assert.NotNull(entry.LastWriteTime);
            if (member.TryGetProperty("target", out JsonElement target)) Assert.Equal(target.GetString(), entry.LinkTarget);
            if (file.Kind != ArchiveEntryKind.File) continue;
            Assert.Equal(member.GetProperty("mode").GetString(), Convert.ToString(file.UnixMode!.Value, 8));
            Assert.Equal(member.GetProperty("sha256").GetString(), XarBuilder.Hash(Read(archive, file)));
        }
        Assert.Contains(members, entry => entry.Kind == ArchiveEntryKind.HardLink);

        int[] files = members.Where(entry => entry.Kind == ArchiveEntryKind.File).Select(entry => entry.Ordinal).ToArray();
        long bytes = files.Sum(ordinal => archive.Entries[ordinal].Length);
        Assert.Equal(bytes, archive.PlanRead(files).SelectedBytes);
        using (ArchiveReadBatch batch = archive.ReadMembers(files, bytes)) Assert.Equal(files.Length, batch.Members.Count);
        Assert.All(archive.Verify(files).Members, member => {
            Assert.Equal(ArchiveVerificationStatus.Verified, member.Status);
            Assert.Equal(member.Entry.Length != 0 || format == "Pkg", (member.IntegrityChecks & ArchiveIntegrityChecks.Digest) != 0);
        });

        using var output = new ArchiveFixtures();
        ArchiveExtractionResult result = ArchiveReader.Extract(path, output.Destination,
            new ArchiveExtractionOptions { OpenPackagesAsInstalledFiles = true, Links = ArchiveExtractionLink.Skip });
        Assert.Equal(members.Where(entry => entry.Kind == ArchiveEntryKind.File).Select(entry => entry.Path).OrderBy(key => key, StringComparer.Ordinal),
            result.Files.Select(file => file.RelativePath).OrderBy(key => key, StringComparer.Ordinal));
        foreach (ExtractedArchiveFile file in result.Files)
            Assert.Equal(expected[file.RelativePath].GetProperty("sha256").GetString(),
                XarBuilder.Hash(File.ReadAllBytes(Path.Combine(output.Destination, file.RelativePath))));
    }

    [Fact]
    public void APackageOpensAsItsOwnMembersUnlessAskedForItsFiles() {
        using (var archive = ArchiveReader.Open(Fixture("tools.pkg"))) {
            Assert.Equal(ArchiveFormat.Xar, archive.Format);
            Assert.Equal(new[] { "Bom", "PackageInfo", "Payload", "Scripts" }, archive.Entries.Select(entry => entry.Path).OrderBy(name => name, StringComparer.Ordinal));
        }
        var packages = new ArchiveExtractionOptions { OpenPackagesAsInstalledFiles = true, AllowedFormats = new[] { ArchiveFormat.Pkg } };
        using var output = new ArchiveFixtures();
        Assert.Throws<NotSupportedException>(() => ArchiveReader.Extract(Fixture("tree-gzip.xar"), output.Destination, packages));
        packages.Links = ArchiveExtractionLink.Skip;
        Assert.Equal(ArchiveFormat.Pkg, ArchiveReader.Extract(Fixture("tools.pkg"), output.Destination, packages).Format);

        byte[] package = File.ReadAllBytes(Fixture("product.pkg"));
        Stream[] slices = { new MemoryStream(package.Take(3000).ToArray()), new MemoryStream(package.Skip(3000).ToArray()) };
        using (var joined = ArchiveReader.Open(slices, new ArchiveReaderOptions { OpenPackagesAsInstalledFiles = true })) Assert.Equal(ArchiveFormat.Pkg, joined.Format);

        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder().AddPlainTextHandlers().AddArchiveHandler().Build();
        Assert.Contains(reader.Enumerate(Fixture("tree-gzip.xar")), chunk => chunk.Text.Contains("Installer packages hold files."));
    }

    [Fact]
    public void MembersOfEveryEncodingAreReadAndOthersAreReported() {
        byte[] text = Encoding.UTF8.GetBytes(string.Concat(Enumerable.Repeat("LZMA data in a XAR member. ", 3)));
        byte[] lzma = Convert.FromBase64String("XQAAgAD//////////wAmFoW8RfDf9TOIuByjXRDX3HdRVbmaJCC6+EFqjZwrir4T3//00vwA");
        byte[] archive = new XarBuilder().File("stored", text).File("zlib", text, "application/x-gzip", XarBuilder.Zlib(text))
            .File("alone", text, "application/x-lzma", lzma).File("xz-as-lzma", text, "application/x-lzma", XarBuilder.Xz(text))
            .File("xz", text, "application/x-xz", XarBuilder.Xz(text)).File("other", text, "application/x-other").Build();
        using var reader = ArchiveReader.Open(new MemoryStream(archive));
        Assert.Equal(new[] { ArchiveCompression.Stored, ArchiveCompression.Deflate, ArchiveCompression.Lzma, ArchiveCompression.Lzma, ArchiveCompression.Xz,
            ArchiveCompression.Unknown }, reader.Entries.Select(entry => entry.Compression));
        Assert.All(reader.Entries.Take(5), entry => Assert.Equal(text, Read(reader, entry)));
        Assert.Equal("XAR_ENCODING", reader.Entries[5].Diagnostic!.Code);
        Assert.Throws<NotSupportedException>(() => reader.OpenRead(5));
    }

    [Fact]
    public void SplitFilesAreJoinedAndOnlyEqualContentIsAHardLink() {
        byte[] first = Bytes(5000, 1), second = Bytes(5000, 2), third = Bytes(70, 3), attributes = { 0, 5, 0x16, 7, 0, 2 };
        byte[] payload = XarBuilder.Cpio(("./large.bin", 1, 2, first), ("./large.bin", 1, 2, second), ("./large.bin", 1, 2, third),
            ("./same.bin", 1, 2, first), ("./same.bin", 1, 2, second), ("./same.bin", 1, 2, third),
            ("./one", 7, 2, first), ("./._one", 7, 2, attributes), ("./two", 7, 2, second), ("./._alone", 8, 1, attributes));
        byte[] package = new XarBuilder().Folder("large.pkg", part => part.File("PackageInfo", Info)
            .File("LargeSegmentedPayload", XarBuilder.Pbzx(payload, 4096))).File("Distribution", Info).Build();

        using var archive = ArchiveReader.Open(new MemoryStream(package), new ArchiveReaderOptions { OpenPackagesAsInstalledFiles = true });

        Assert.Equal(new (string, ArchiveEntryKind, long, bool)[] {
            ("large.pkg/large.bin", ArchiveEntryKind.File, 10070, false), ("large.pkg/same.bin", ArchiveEntryKind.HardLink, 10070, false),
            ("large.pkg/one", ArchiveEntryKind.File, 5000, false), ("large.pkg/._one", ArchiveEntryKind.File, 6, true),
            ("large.pkg/two", ArchiveEntryKind.File, 5000, false), ("large.pkg/._alone", ArchiveEntryKind.File, 6, false)
        }, archive.Entries.Select(entry => (entry.Path, entry.Kind, entry.Length, entry.IsAssociatedFile)));
        Assert.Equal(first.Concat(second).Concat(third), Read(archive, archive.Entries[0]));
        Assert.Equal(ArchiveVerificationStatus.Verified, archive.Verify(new[] { 0 }).Members[0].Status);
        Assert.Equal(second, Read(archive, archive.Entries[4]));

        // The same records in an ordinary payload are two files with one name.
        byte[] ordinary = new XarBuilder().File("PackageInfo", Info).File("Payload", payload).Build();
        using var repeated = ArchiveReader.Open(new MemoryStream(ordinary), new ArchiveReaderOptions { OpenPackagesAsInstalledFiles = true });
        Assert.Equal(3, repeated.Entries.Count(entry => entry.Path == "large.bin"));
    }

    public static TheoryData<string, byte[]> Invalid => new() {
        { "a document type", new XarBuilder { Prolog = "<!DOCTYPE xar [<!ENTITY a \"b\">]>" }.Build() },
        { "another header algorithm", new XarBuilder { HeaderAlgorithm = 1 }.Build() },
        { "malformed XML", new XarBuilder().Raw("<file id=\"1\"><name>a</name>").Build() },
        { "no name", new XarBuilder().Raw("<file id=\"1\"><type>file</type></file>").Build() },
        { "a path as a name", new XarBuilder().File("a/b", Info).Build() },
        { "a file inside a file", new XarBuilder().Raw("<file id=\"1\"><name>a</name><type>file</type><file id=\"2\"><name>b</name></file></file>").Build() },
        { "a hard link to nothing", new XarBuilder().Raw("<file id=\"1\"><name>a</name><type link=\"9\">hardlink</type></file>").Build() },
        { "a hard link to itself", new XarBuilder().Raw("<file id=\"1\"><name>a</name><type link=\"1\">hardlink</type></file>").Build() },
        { "data outside the heap", new XarBuilder().File("a", Info, offset: 4000).Build() },
        { "an overflowing offset", new XarBuilder().File("a", Info, offset: long.MaxValue).Build() },
        { "a short name in base64", new XarBuilder().Raw("<file id=\"1\"><name enctype=\"base64\">a</name></file>").Build() },
        { "a damaged table", Damage(new XarBuilder().File("a", Info).Build(), 30) },
        { "a truncated heap", Truncate(new XarBuilder().File("a", Info).Build(), 1) },
        { "a truncated table", Truncate(new XarBuilder().File("a", Info).Build(), 100) }
    };

    [Theory]
    [MemberData(nameof(Invalid))]
    public void AnInvalidTableOfContentsIsRefused(string reason, byte[] archive) {
        Assert.NotEmpty(reason);
        Assert.Throws<OfficeInvalidFileException>(() => ArchiveReader.Open(new MemoryStream(archive)));
        Assert.Throws<OfficeInvalidFileException>(() => ArchiveRecovery.Recover(new MemoryStream(archive), new MemoryStream()));
    }

    [Fact]
    public void DamagedContentIsFoundWhenReadAndLeftOutOfRecovery() {
        byte[] good = Bytes(300, 1), bad = Bytes(300, 2);
        byte[] archive = new XarBuilder().File("good", good).File("bad", bad).File("packed", bad, "application/x-gzip", XarBuilder.Zlib(good)).Build();
        archive[archive.Length - XarBuilder.Zlib(good).Length - 1] ^= 1;
        using (var reader = ArchiveReader.Open(new MemoryStream(archive))) {
            Assert.Equal(new[] { ArchiveVerificationStatus.Verified, ArchiveVerificationStatus.Invalid, ArchiveVerificationStatus.Invalid },
                reader.Verify().Members.Select(member => member.Status));
            Assert.Throws<OfficeInvalidFileException>(() => reader.OpenRead(1));
        }
        using var repaired = new MemoryStream();
        ArchiveRecoveryResult result = ArchiveRecovery.Recover(new MemoryStream(archive), repaired);
        Assert.Equal(new[] { "good" }, result.Members.Select(member => member.Path));
        Assert.Equal(2, result.SkippedMembers.Count);

        // Nothing of a package is listed when its payload fails its checksum.
        byte[] package = new XarBuilder().File("PackageInfo", Info).File("Payload", XarBuilder.Cpio(("./a", 1, 1, good))).Build();
        package[package.Length - 200] ^= 1;
        Assert.Throws<OfficeInvalidFileException>(() => ArchiveReader.Open(new MemoryStream(package), new ArchiveReaderOptions { OpenPackagesAsInstalledFiles = true }));
    }

    [Fact]
    public void AnEmptyPayloadIsCheckedToo() {
        var options = new ArchiveReaderOptions { OpenPackagesAsInstalledFiles = true };
        const string payload = "<file id=\"9\"><name>Payload</name><type>file</type>";
        using (var archive = ArchiveReader.Open(new MemoryStream(new XarBuilder().File("PackageInfo", Info).Raw(payload + "</file>").Build()), options))
            Assert.Empty(archive.Entries);
        using (var archive = ArchiveReader.Open(new MemoryStream(new XarBuilder().File("PackageInfo", Info).File("Payload", new byte[0]).Build()), options))
            Assert.Empty(archive.Entries);
        byte[] damaged = new XarBuilder().File("PackageInfo", Info).Raw(payload + "<data><extracted-checksum style=\"sha256\">" + XarBuilder.Hash(Info)
            + "</extracted-checksum><offset>0</offset><size>0</size><length>0</length></data></file>").Build();
        Assert.Throws<OfficeInvalidFileException>(() => ArchiveReader.Open(new MemoryStream(damaged), options));
    }

    [Fact]
    public void RecoversTheInstalledFilesWhenThePackageFormatIsNamed() {
        using var package = File.OpenRead(Fixture("tools.pkg"));
        using var output = new MemoryStream();
        ArchiveRecoveryResult result = ArchiveRecovery.Recover(package, output, ArchiveFormat.Pkg,
            new ArchiveExtractionOptions { OpenPackagesAsInstalledFiles = true, AllowedFormats = new[] { ArchiveFormat.Pkg }, Links = ArchiveExtractionLink.Skip });
        Assert.NotEmpty(result.Members);
        Assert.DoesNotContain(result.Members, member => member.Path == "PackageInfo");
    }

    [Fact]
    public void UnsafeNamesAreNotExtractedAndUnknownPayloadsAreNotSupported() {
        using var output = new ArchiveFixtures();
        var options = new ArchiveExtractionOptions { OpenPackagesAsInstalledFiles = true };
        byte[][] unsafeArchives = {
            new XarBuilder().Folder("..", folder => folder.File("escape", Info)).Build(),
            new XarBuilder().File("PackageInfo", Info).File("Payload", XarBuilder.Cpio(("./../escape", 1, 1, Info))).Build(),
            new XarBuilder().File("Distribution", Info).Folder("a.pkg", part => part.File("PackageInfo", Info)
                .File("Payload", XarBuilder.Cpio(("../../escape", 1, 1, Info)))).Build()
        };
        foreach (byte[] archive in unsafeArchives)
            Assert.Throws<OfficeInvalidFileException>(() => ArchiveReader.Extract(new MemoryStream(archive), output.Destination, options));
        Assert.False(File.Exists(Path.Combine(output.Root, "escape")));

        byte[] cpio = XarBuilder.Cpio(("./a", 1, 1, Info));
        byte[] lzfse = new XarBuilder().File("PackageInfo", Info).File("Payload", XarBuilder.Pbzx(cpio, 4096, "pbze")).Build();
        Assert.Throws<NotSupportedException>(() => ArchiveReader.Open(new MemoryStream(lzfse), new ArchiveReaderOptions { OpenPackagesAsInstalledFiles = true }));
    }

    [Fact]
    public void ReaderLimitsApplyToTheTableOfContentsAndPayloads() {
        byte[] archive = new XarBuilder().Folder("a", a => a.Folder("b", b => b.File("c", Bytes(300, 1), "application/x-gzip", XarBuilder.Zlib(Bytes(300, 1)))))
            .Build();
        byte[] package = new XarBuilder().File("PackageInfo", Info)
            .File("Payload", XarBuilder.Pbzx(XarBuilder.Cpio(("./zeros", 1, 1, new byte[4 << 20])), 1 << 20)).Build();
        void Exceeds(byte[] input, string limit, ArchiveReaderOptions options) =>
            Assert.Equal(limit, Assert.Throws<OfficeLimitExceededException>(() => ArchiveReader.Open(new MemoryStream(input), options)).LimitName);
        Exceeds(archive, nameof(ArchiveReaderOptions.MaxMetadataBytes), new() { MaxMetadataBytes = 512 });
        Exceeds(archive, nameof(ArchiveReaderOptions.MaxEntryCount), new() { MaxEntryCount = 2 });
        Exceeds(archive, nameof(ArchiveReaderOptions.MaxPathDepth), new() { MaxPathDepth = 2 });
        Exceeds(archive, nameof(ArchiveReaderOptions.MaxPathLength), new() { MaxPathLength = 4 });
        using (var listed = ArchiveReader.Open(new MemoryStream(archive), new ArchiveReaderOptions { MaxEntryBytes = 299 }))
            Assert.Equal(nameof(ArchiveReaderOptions.MaxEntryBytes), Assert.Throws<OfficeLimitExceededException>(() => listed.OpenRead(2)).LimitName);
        Exceeds(archive, nameof(ArchiveReaderOptions.MaxExpandedBytes), new() { MaxExpandedBytes = 299 });
        Exceeds(package, nameof(ArchiveReaderOptions.MaxExpandedBytes), new() { OpenPackagesAsInstalledFiles = true, MaxExpandedBytes = 1 << 20, MaxEntryCount = 10 });
        Exceeds(package, nameof(ArchiveReaderOptions.MaxDecompressionWorkBytes), new() { OpenPackagesAsInstalledFiles = true, MaxDecompressionWorkBytes = 1 << 20 });
        using var reader = ArchiveReader.Open(new MemoryStream(archive), new ArchiveReaderOptions { MaxDecompressionWorkBytes = 2000 });
        for (int read = 0; ; read++) {
            Assert.True(read < 10);
            try { reader.OpenRead(2).Dispose(); }
            catch (OfficeLimitExceededException error) { Assert.Equal(nameof(ArchiveReaderOptions.MaxDecompressionWorkBytes), error.LimitName); break; }
        }
    }

    private static byte[] Damage(byte[] data, int offset) { data[offset] = 0xff; return data; }

    private static byte[] Truncate(byte[] data, int count) => data.Take(data.Length - count).ToArray();

    private static byte[] Bytes(int length, int seed) {
        var bytes = new byte[length];
        new Random(seed).NextBytes(bytes);
        return bytes;
    }

    private static byte[] Read(ArchiveReader archive, ArchiveEntry entry) {
        using Stream content = archive.OpenRead(entry.Ordinal);
        using var copy = new MemoryStream();
        content.CopyTo(copy);
        return copy.ToArray();
    }

    private static string Fixture(string name) => Path.Combine(AppContext.BaseDirectory, "Fixtures", "Xar", name);
}
