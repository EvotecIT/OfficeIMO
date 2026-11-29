using System.IO.Compression;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Archives.Tests;

public sealed class ArchiveLifecycleTests {
    [Theory]
    [InlineData("zip")]
    [InlineData("tar")]
    [InlineData("tar.gz")]
    public void FolderRoundTripPreservesEmptyDirectoriesAndModificationTimes(string format) {
        var time = new DateTimeOffset(2002, 4, 8, 6, 0, 0, TimeSpan.Zero);
        var entries = new[] {
            ArchiveWriteEntry.Directory("docs", time),
            ArchiveWriteEntry.Directory("docs/empty", time),
            ArchiveWriteEntry.File("docs/hello.txt", new byte[] { 65 }, time, unixExecuteBits: 0x40)
        };
        using var archive = new MemoryStream();
        if (format == "zip") ZipArchiveWriter.Create(archive, entries);
        else TarArchiveWriter.Create(archive, entries, new TarArchiveWriterOptions { GZip = format == "tar.gz" });
        archive.Position = 0;
        using (ArchiveInspection inventory = ArchiveInspector.Open(archive)) {
            var file = Assert.Single(inventory.Entries, entry => entry.Kind == ArchiveEntryKind.File);
            Assert.Equal(time, file.LastWriteTime);
            Assert.Equal(0x1e4, file.UnixMode);
        }
        using var fixture = new ArchiveFixtures();
        ArchiveExtractor.Extract(archive, fixture.Destination, new ArchiveExtractionOptions { RestoreUnixExecutePermissions = true });
        string directory = Path.Combine(fixture.Destination, "docs");
        string filePath = Path.Combine(directory, "hello.txt");
        Assert.Equal("A", File.ReadAllText(filePath));
        Assert.True(Directory.Exists(Path.Combine(directory, "empty")));
        Assert.Equal(time.UtcDateTime, File.GetLastWriteTimeUtc(filePath));
        Assert.Equal(time.UtcDateTime, Directory.GetLastWriteTimeUtc(directory));
#if NET6_0_OR_GREATER
        if (!OperatingSystem.IsWindows())
            Assert.True((File.GetUnixFileMode(filePath) & UnixFileMode.UserExecute) != 0);
#endif
    }

    [Theory]
    [InlineData("IndependentTar", "bsdtar-pax.tar.gz", "docs/hello.txt", "Hello from an independent TAR producer.\n")]
    [InlineData("IndependentSevenZip", "solid-lzma2.7z", "notes/café.txt", "Harbour lights, chapter two.\n")]
    public void IndependentProducerMembersUseTheCommonInspectionSession(string folder, string name, string member, string expectedPrefix) {
        string path = Path.Combine(AppContext.BaseDirectory, "Fixtures", folder, name);
        using var archive = ArchiveInspector.Open(path);
        var entry = Assert.Single(archive.Entries, item => item.AuthoredPath == member);
        var plan = archive.PlanRead(new[] { entry.Ordinal });
        Assert.Equal(entry.Length, plan.SelectedBytes);
        Assert.Equal(archive.Format == ArchiveFormat.SevenZip ? 1 : 0, plan.SevenZipFolderCount);

        using var output = new MemoryStream();
        archive.CopyTo(entry.Ordinal, output);
        Assert.StartsWith(expectedPrefix, Encoding.UTF8.GetString(output.ToArray()));
        var verified = Assert.Single(archive.Verify(new[] { entry.Ordinal }).Members);
        Assert.Equal(ArchiveVerificationStatus.Verified, verified.Status);
        Assert.Equal(ArchiveIntegrityChecks.Structure | ArchiveIntegrityChecks.Checksum, verified.IntegrityChecks);
        using var batch = archive.ReadMembers(new[] { entry.Ordinal }, entry.Length);
        Assert.Equal(entry.Length, Assert.Single(batch.Members).Content.Length);
        if (archive.Format == ArchiveFormat.SevenZip) Assert.Equal(plan.DecodedBytes, batch.DecodedFolderBytes);
    }

    [Fact]
    public void ZipUpdatePreservesCompressedBytesAndSupportsAllFourEdits() {
        using var fixture = new ArchiveFixtures();
        byte[] original = ZipArchiveWriterTests.Write(new[] {
            ArchiveWriteEntry.File("remove.txt", new byte[] { 1 }),
            ArchiveWriteEntry.File("keep.txt", ZipArchiveWriterTests.Text),
            ArchiveWriteEntry.File("rename.txt", ZipArchiveWriterTests.Text),
            ArchiveWriteEntry.File("replace.txt", new byte[] { 2 })
        }, new ZipArchiveWriterOptions { UseDataDescriptors = true });
        string path = fixture.Package(original);
        ZipArchiveEditor.Update(path, edits => {
            Assert.Equal(new[] { "remove.txt", "keep.txt", "rename.txt", "replace.txt" }, edits.Names);
            edits.Remove(0);
            edits.Rename(2, "renamed-ł.txt");
            edits.Replace(3, ArchiveWriteEntry.File("replace.txt", new byte[] { 65 }));
            edits.Add(ArchiveWriteEntry.File("added.txt", new byte[] { 66 }));
        });

        byte[] updated = File.ReadAllBytes(path);
        Assert.Equal(CompressedPayload(original, 1), CompressedPayload(updated, 0));
        Assert.Equal(CompressedPayload(original, 2), CompressedPayload(updated, 1));
        using var runtime = new ZipArchive(new MemoryStream(updated), ZipArchiveMode.Read);
        Assert.Equal(new[] { "keep.txt", "renamed-ł.txt", "replace.txt", "added.txt" }, runtime.Entries.Select(item => item.FullName));
        using var replacement = runtime.GetEntry("replace.txt")!.Open();
        Assert.Equal(65, replacement.ReadByte());
        using var added = runtime.GetEntry("added.txt")!.Open();
        Assert.Equal(66, added.ReadByte());
        using var inspection = ArchiveInspector.Open(path);
        Assert.All(inspection.Verify().Members, member => Assert.Equal(ArchiveVerificationStatus.Verified, member.Status));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void WinZipAesWriterProducesReadableMembersWithDistinctSalts(bool descriptors) {
        const string password = "archive test password";
        byte[] data = Enumerable.Range(0, 5000).Select(value => (byte)value).ToArray();
        byte[] archive = ZipArchiveWriterTests.Write(new[] {
            ArchiveWriteEntry.File("first.bin", data),
            ArchiveWriteEntry.File("second.bin", data),
            ArchiveWriteEntry.File("empty.bin", Array.Empty<byte>())
        }, new ZipArchiveWriterOptions { WinZipAesPassword = password, UseDataDescriptors = descriptors });

        Assert.False(EncryptedSalt(archive, 0).SequenceEqual(EncryptedSalt(archive, 1)));
        Assert.Throws<ArchivePasswordException>(() => ArchiveReader.ReadZip(archive));
        using var inventory = ArchiveInspector.Open(new MemoryStream(archive), new ArchiveInspectionOptions { ZipPassword = password });
        using var batch = inventory.ReadMembers(new[] { 1, 0, 2 }, data.Length * 2);
        foreach (var member in batch.Members.Take(2)) {
            using var output = new MemoryStream();
            member.Content.CopyTo(output);
            Assert.Equal(data, output.ToArray());
        }
        Assert.Equal(0, batch.Members[2].Content.Length);
        Assert.Equal(ArchiveIntegrityChecks.Structure | ArchiveIntegrityChecks.Authentication,
            Assert.Single(inventory.Verify(new[] { 2 }).Members).IntegrityChecks);
    }

    [Fact]
    public void EmptyEncryptedMemberIsRefusedByTheWorkLimitBeforePasswordChecking() {
        byte[] archive = ZipArchiveWriterTests.Write(new[] { ArchiveWriteEntry.File("empty", Array.Empty<byte>()) },
            new ZipArchiveWriterOptions { WinZipAesPassword = "archive test password" });
        var budget = new ArchiveOperationBudget();
        var error = Assert.Throws<OfficeInspectionResourceLimitException>(() => ArchiveReader.ReadZip(archive, new ArchiveReadOptions {
            MaxDecompressionWorkBytes = 128, OperationBudget = budget, ZipPassword = "incorrect password"
        }));
        Assert.Equal(nameof(ArchiveReadOptions.MaxDecompressionWorkBytes), error.LimitName);
        Assert.Equal(0, budget.Usage.DecompressionWorkBytes);
    }

    private static byte[] EncryptedSalt(byte[] source, int ordinal) {
        using var input = new MemoryStream(source);
        var records = new List<OfficeArchiveSafety.ZipCentralDirectoryRecord>();
        Assert.True(OfficeArchiveSafety.ScanZipCentralDirectoryForExtraction(input, input.Length, 20, records, CancellationToken.None).IsValid);
        long start = OfficeArchiveSafety.ValidateEntryPayload(input, records[ordinal], encrypted: true);
        return source.Skip((int)start).Take(16).ToArray();
    }

    [Fact]
    public void FailedZipUpdateLeavesTheOriginalBytes() {
        using var fixture = new ArchiveFixtures();
        byte[] original = ZipArchiveWriterTests.Write(new[] { ArchiveWriteEntry.File("original.txt", new byte[] { 1 }) });
        string path = fixture.Package(original);
        Assert.Throws<IOException>(() => ZipArchiveEditor.Update(path,
            edits => edits.Add(ArchiveWriteEntry.File("added.txt", () => throw new IOException("Source read failed.")))));
        Assert.Equal(original, File.ReadAllBytes(path));
        Assert.Single(Directory.GetFiles(fixture.Root));
    }

    private static byte[] CompressedPayload(byte[] source, int ordinal) {
        using var input = new MemoryStream(source);
        var records = new List<OfficeArchiveSafety.ZipCentralDirectoryRecord>();
        Assert.True(OfficeArchiveSafety.ScanZipCentralDirectoryForExtraction(input, input.Length, 20, records, CancellationToken.None).IsValid);
        var record = records[ordinal];
        long start = OfficeArchiveSafety.ValidateEntryPayload(input, record);
        return source.Skip((int)start).Take((int)record.CompressedSize).ToArray();
    }
}
