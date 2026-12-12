using System.IO.Compression;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Archives.Tests;

public sealed class ArchiveLifecycleTests {
    [Theory]
    [InlineData("zip")]
    [InlineData("zip-darwin")]
    [InlineData("tar")]
    [InlineData("tar.gz")]
    public void FolderRoundTripPreservesEmptyDirectoriesAndModificationTimes(string format) {
        var time = new DateTimeOffset(2002, 4, 8, 6, 0, 0, TimeSpan.Zero);
        var entries = new[] {
            ArchiveWriteEntry.Directory("docs", time),
            ArchiveWriteEntry.Directory("docs/empty", time),
            ArchiveWriteEntry.File("docs/hello.txt", new byte[] { 65 }, time, unixMode: 0x1E4)
        };
        using var archive = new MemoryStream();
        if (format.StartsWith("zip", StringComparison.Ordinal)) TestArchives.Write(ArchiveFormat.Zip, archive, entries);
        else TestArchives.Write(new ArchiveFormat(ArchiveContainer.Tar, format == "tar.gz" ? ArchiveCompression.GZip : ArchiveCompression.Stored), archive, entries);
        archive.Position = 0;
        if (format == "zip-darwin") {
            var records = new List<OfficeArchiveSafety.ZipCentralDirectoryRecord>();
            Assert.True(OfficeArchiveSafety.ScanZipCentralDirectoryForExtraction(archive, archive.Length, 20, records, CancellationToken.None).IsValid);
            foreach (var record in records) archive.GetBuffer()[record.CentralHeaderOffset + 5] = 19;
            archive.Position = 0;
        }
        using (ArchiveReader inventory = ArchiveReader.Open(archive)) {
            var file = Assert.Single(inventory.Entries, entry => entry.Kind == ArchiveEntryKind.File);
            Assert.Equal(time, file.LastWriteTime);
            Assert.Equal(0x1e4, file.UnixMode);
        }
        using var fixture = new ArchiveFixtures();
        ArchiveReader.Extract(archive, fixture.Destination, new ArchiveExtractionOptions { UnixPermissions = ArchiveExtractionPermissions.Execute });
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
    [InlineData("IndependentRar5", "stored.rar", "notes/café.txt", "The north quay.\n")]
    public void IndependentProducerMembersUseTheCommonInspectionSession(string folder, string name, string member, string expectedPrefix) {
        string path = Path.Combine(AppContext.BaseDirectory, "Fixtures", folder, name);
        using var archive = ArchiveReader.Open(path);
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
        if (archive.Format == ArchiveFormat.SevenZip) Assert.Equal(plan.DecodedBytes, batch.DecodedBytes);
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
        ArchiveEditor.Update(path, edits => {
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
        using var inspection = ArchiveReader.Open(path);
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
        }, new ZipArchiveWriterOptions { Password = password, UseDataDescriptors = descriptors });

        Assert.False(EncryptedSalt(archive, 0).SequenceEqual(EncryptedSalt(archive, 1)));
        Assert.Throws<ArchivePasswordException>(() => ArchiveFormatReader.ReadZip(archive));
        using var inventory = ArchiveReader.Open(new MemoryStream(archive), new ArchiveReaderOptions { Password = password });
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
            new ZipArchiveWriterOptions { Password = "archive test password" });
        var budget = new ArchiveOperationBudget();
        var error = Assert.Throws<OfficeInspectionResourceLimitException>(() => ArchiveFormatReader.ReadZip(archive, new ArchiveMemberReadOptions {
            MaxDecompressionWorkBytes = 128, OperationBudget = budget, Password = "incorrect password"
        }));
        Assert.Equal(nameof(ArchiveDecompressionOptions.MaxDecompressionWorkBytes), error.LimitName);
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
        Assert.Throws<ArgumentException>(() => ArchiveEditor.Update(path, edits => edits.Rename(0, "renamed.txt"),
            new ArchiveWriterOptions { CabCompression = ArchiveCompression.Lzx }));
        Assert.Equal(original, File.ReadAllBytes(path));
        Assert.Throws<IOException>(() => ArchiveEditor.Update(path,
            edits => edits.Add(ArchiveWriteEntry.File("added.txt", () => throw new IOException("Source read failed.")))));
        Assert.Equal(original, File.ReadAllBytes(path));
        Assert.Single(Directory.GetFiles(fixture.Root));
    }

    [Fact]
    public void AnUpdateRejectsAnArchiveChangedAfterItsEditInventoryWasRead() {
        using var fixture = new ArchiveFixtures();
        byte[] original = ZipArchiveWriterTests.Write(new[] { ArchiveWriteEntry.File("original.txt", new byte[] { 1 }) });
        byte[] newer = ZipArchiveWriterTests.Write(new[] { ArchiveWriteEntry.File("newer.txt", new byte[] { 2 }) });
        string path = fixture.Package(original);

        var error = Assert.Throws<IOException>(() => ArchiveEditor.Update(path, edits => {
            Assert.Equal("original.txt", Assert.Single(edits.Names));
            File.WriteAllBytes(path, newer);
            edits.Remove(0);
        }));
        Assert.Contains("changed while", error.Message);
        Assert.Equal(newer, File.ReadAllBytes(path));
    }

    [Fact]
    public void ZipUpdateRetainsACompatibleWideDescriptorAtThePhysicalMemberBoundary() {
        byte[] original = ZipArchiveWriterTests.Write(new[] { ArchiveWriteEntry.File("empty", Array.Empty<byte>()) },
            new ZipArchiveWriterOptions { UseDataDescriptors = true });
        int central = (int)BitConverter.ToUInt32(original, original.Length - 6);
        byte[] wide = original.Take(central).Concat(new byte[8]).Concat(original.Skip(central)).ToArray();
        BitConverter.GetBytes((uint)(central + 8)).CopyTo(wide, wide.Length - 6);
        byte[] descriptor = wide.Skip(central - 16).Take(24).ToArray();
        using var fixture = new ArchiveFixtures();
        string path = fixture.Package(wide);

        ArchiveEditor.Update(path, edits => edits.Rename(0, "renamed"));

        byte[] edited = File.ReadAllBytes(path);
        int editedCentral = (int)BitConverter.ToUInt32(edited, edited.Length - 6);
        Assert.Equal(descriptor, edited.Skip(editedCentral - 24).Take(24).ToArray());
        using var inspection = ArchiveReader.Open(path);
        Assert.Equal(ArchiveVerificationStatus.Verified, Assert.Single(inspection.Verify().Members).Status);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ZipUpdatePreservesTheDeclaredArchiveCommentAndRefusesTrailingBytes(bool trailingBytes) {
        byte[] zip = ZipArchiveWriterTests.Write(new[] { ArchiveWriteEntry.File("original.txt", new byte[] { 65 }) });
        byte[] comment = Encoding.ASCII.GetBytes("archive comment");
        BitConverter.GetBytes((ushort)comment.Length).CopyTo(zip, zip.Length - 2);
        byte[] original = zip.Concat(comment).Concat(trailingBytes ? new byte[] { 10 } : Array.Empty<byte>()).ToArray();
        using var fixture = new ArchiveFixtures();
        string path = fixture.Package(original);

        using (var inventory = ArchiveReader.Open(path))
            Assert.Equal("original.txt", Assert.Single(inventory.Entries).RawName);

        if (trailingBytes) {
            var error = Assert.Throws<NotSupportedException>(() => ArchiveEditor.Update(path, edits => edits.Rename(0, "renamed.txt")));
            Assert.Contains("bytes after", error.Message);
            Assert.Equal(original, File.ReadAllBytes(path));
            Assert.Single(Directory.GetFiles(fixture.Root));
        } else {
            ArchiveEditor.Update(path, edits => edits.Rename(0, "renamed.txt"));
            byte[] updated = File.ReadAllBytes(path);
            Assert.Equal(comment.Length, BitConverter.ToUInt16(updated, updated.Length - comment.Length - 2));
            Assert.Equal(comment, updated.Skip(updated.Length - comment.Length).ToArray());
            using var inventory = ArchiveReader.Open(path);
            Assert.Equal("renamed.txt", Assert.Single(inventory.Entries).RawName);
        }
    }

    [Theory]
    [InlineData("ascii", false)]
    [InlineData("łódź", true)]
    public void ZipRenamePreservesTheEncodingContractOfLegacyComments(string newName, bool unicode) {
        byte[] original = ZipArchiveWriterTests.Write(new[] { ArchiveWriteEntry.File("original", new byte[] { 1 }) });
        byte[] comment = { 0xa3, 0xf3, (byte)'d', 0x9f }; // Łódź in CP1250.
        int central = (int)BitConverter.ToUInt32(original, original.Length - 6);
        int end = original.Length - 22;
        byte[] named = original.Take(end).Concat(comment).Concat(original.Skip(end)).ToArray();
        BitConverter.GetBytes((ushort)comment.Length).CopyTo(named, central + 32);
        BitConverter.GetBytes((uint)(end - central + comment.Length)).CopyTo(named, named.Length - 10);
        using var fixture = new ArchiveFixtures();
        string path = fixture.Package(named);

        ArchiveEditor.Update(path, edits => edits.Rename(0, newName),
            readerOptions: new ArchiveReaderOptions { ZipLegacyCodePage = 1250 });

        byte[] edited = File.ReadAllBytes(path);
        int editedCentral = (int)BitConverter.ToUInt32(edited, edited.Length - 6);
        Assert.Equal(unicode, (BitConverter.ToUInt16(edited, editedCentral + 8) & 0x0800) != 0);
        int commentOffset = editedCentral + 46 + BitConverter.ToUInt16(edited, editedCentral + 28)
            + BitConverter.ToUInt16(edited, editedCentral + 30);
        Assert.Equal(unicode ? Encoding.UTF8.GetBytes("Łódź") : comment,
            edited.Skip(commentOffset).Take(BitConverter.ToUInt16(edited, editedCentral + 32)).ToArray());
    }

    [Theory]
    [InlineData(null)]
    [InlineData("archive test password")]
    public void AFailedDirectMemberWriteCannotPublishAnIncompleteCentralDirectory(string? password) {
        using var destination = new FailingWriteOnce();
        using (var writer = new ZipArchiveWriter(destination, new ZipArchiveWriterOptions {
                   Compression = ArchiveCompression.Stored, UseDataDescriptors = true, Password = password
               }, leaveOpen: true)) {
            using Stream member = writer.CreateEntry("file");
            destination.FailNextWrite = true;
            Assert.Throws<IOException>(() => member.Write(new byte[] { 1 }, 0, 1));
        }
        Assert.Throws<ArchiveCorruptionException>(() => ArchiveReader.Open(destination));
    }

    private sealed class FailingWriteOnce : MemoryStream {
        internal bool FailNextWrite { get; set; }
        public override void Write(byte[] buffer, int offset, int count) {
            if (FailNextWrite) {
                FailNextWrite = false;
                throw new IOException("The next write fails.");
            }
            base.Write(buffer, offset, count);
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void StreamExtractionAdmitsTheSharedBudgetBeforeStagingTheInput(bool rejectDepth) {
        using var input = new MemoryStream(new byte[4096]);
        var root = new ArchiveOperationBudget(new ArchiveOperationLimits { MaxInputBytes = 0, MaxDepth = 0 });
        using var fixture = new ArchiveFixtures();

        var error = Assert.Throws<OfficeInspectionResourceLimitException>(() => ArchiveReader.Extract(input, fixture.Destination,
            new ArchiveExtractionOptions { OperationBudget = rejectDepth ? root.CreateNested() : root }));
        Assert.Equal(rejectDepth ? "Operation.MaxDepth" : "Operation.MaxInputBytes", error.LimitName);
        Assert.Equal(rejectDepth ? 0 : 1, input.Position);
        Assert.False(Directory.Exists(fixture.Destination));
    }

    [Fact]
    public void TarDatesOutsideTheWindowsFileTimeRangeDoNotPreventExtraction() {
        if (Environment.OSVersion.Platform != PlatformID.Win32NT) return;
        var timestamp = new DateTimeOffset(1000, 2, 3, 0, 0, 0, TimeSpan.Zero);
        byte[] archive = TarArchiveTests.Write(new[] {
            ArchiveWriteEntry.Directory("old", timestamp), ArchiveWriteEntry.File("old/note.txt", new byte[] { 65 }, timestamp)
        });
        using var input = new MemoryStream(archive);
        using var inspection = ArchiveReader.Open(input);
        Assert.All(inspection.Entries, entry => Assert.Equal(timestamp, entry.LastWriteTime));
        using var fixture = new ArchiveFixtures();
        ArchiveReader.Extract(input, fixture.Destination);
        Assert.Equal("A", File.ReadAllText(Path.Combine(fixture.Destination, "old", "note.txt")));
    }

    [Theory]
    [InlineData("IndependentXzLzip", "text-preset0.xz", null, true)]
    [InlineData("IndependentXzLzip", "text-preset0.xz", "", false)]
    [InlineData("IndependentZstandard", "text-level3-check.zst", null, true)]
    [InlineData("IndependentZstandard", "text-level19-nocheck.zst", null, false)]
    [InlineData("IndependentZstandard", "text-level3-check.zst", "text-level19-nocheck.zst", false)]
    public void WrapperVerificationReportsChecksumsOnlyWhenEveryPayloadIsCovered(string folder, string first, string? second,
        bool checksummed) {
        string root = Path.Combine(AppContext.BaseDirectory, "Fixtures", folder);
        byte[] frame = File.ReadAllBytes(Path.Combine(root, first));
        byte[] input = second == null ? frame : frame.Concat(second.Length == 0
            ? XzLzipArchiveTests.UncompressedChunksStream(0x16, new byte[] { 65 })
            : File.ReadAllBytes(Path.Combine(root, second))).ToArray();
        using var inspection = ArchiveReader.Open(new MemoryStream(input));
        ArchiveMemberVerification verified = Assert.Single(inspection.Verify().Members);
        Assert.Equal(ArchiveVerificationStatus.Verified, verified.Status);
        Assert.Equal(checksummed, (verified.IntegrityChecks & ArchiveIntegrityChecks.Checksum) != 0);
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
