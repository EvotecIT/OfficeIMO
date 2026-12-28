using System.Buffers.Binary;
using System.Text;

namespace OfficeIMO.Archives.Tests;

/// <summary>Recovery keeps every member that passes its format's checks, and accounts for every other scanned byte or
/// listed member.</summary>
public sealed class ArchiveRecoveryTests {
    private static readonly DateTimeOffset Time = new(2021, 6, 15, 10, 30, 0, TimeSpan.Zero);

    private static byte[] Text(string seed) => Encoding.UTF8.GetBytes(string.Concat(Enumerable.Repeat(seed + " line of text\n", 200)));

    private static byte[] Archive(bool descriptors) {
        using var output = new MemoryStream();
        using (var writer = new ZipArchiveWriter(output, new ZipArchiveWriterOptions { DataDescriptors = descriptors, LeaveOpen = true })) {
            writer.AddDirectory("docs", Time);
            writer.AddFile("docs/first.txt", Text("first"), Time);
            writer.AddFile("docs/second.txt", Text("second"), Time);
            writer.AddFile("third.txt", Text("third"), Time);
            writer.Complete();
        }
        return output.ToArray();
    }

    [Fact]
    public void RecoverySelectsNormalizedPathsOnceAndSeparatesExclusionsFromDamage() {
        foreach (var format in new[] { ArchiveFormat.Zip, ArchiveFormat.Tar, ArchiveFormat.TarGZip, ArchiveFormat.SevenZip }) {
            byte[] data = Write(format, ("docs/keep", Text("keep"), 420), ("docs/drop", Text("drop"), 420));
            using var input = new MemoryStream(data);
            using var repaired = new MemoryStream();
            var seen = new List<string>();
            var report = ArchiveRecovery.Recover(input, repaired, format, new ArchiveExtractionOptions {
                IncludeFile = path => { seen.Add(path); return path == "docs/keep"; }
            });
            Assert.Equal(new[] { "docs/keep", "docs/drop" }, seen);
            Assert.Equal(new[] { "docs", "docs/drop" }, report.ExcludedPaths);
            Assert.Empty(report.SkippedMembers);
            Assert.Null(report.DecodingError);
            Assert.Equal("docs/keep", Assert.Single(report.Members).Path);
            repaired.Position = 0;
            using var archive = ArchiveReader.Open(repaired);
            Assert.Equal(Text("keep"), Assert.Single(archive.ReadFiles()).Bytes.ToArray());
        }
    }

    [Fact]
    public void ZipFilterSkipsUnselectedExpansionAndHonorsUnixLinkMetadata() {
        using var source = new MemoryStream();
        using (var zip = new System.IO.Compression.ZipArchive(source, System.IO.Compression.ZipArchiveMode.Create, true)) {
            zip.CreateEntry("docs\\");
            var large = zip.CreateEntry("docs\\large", System.IO.Compression.CompressionLevel.NoCompression);
            using (var content = large.Open()) content.Write(new byte[1024], 0, 1024);
            var link = zip.CreateEntry("link");
            link.ExternalAttributes = unchecked((int)0xa1ff0000);
            using (var content = link.Open()) content.WriteByte((byte)'a');
            using (var content = zip.CreateEntry("a").Open()) content.WriteByte(42);
        }
        // Set the creator of the link to Unix regardless of the host running this test.
        byte[] bytes = source.ToArray();
        int central = BinaryPrimitives.ReadInt32LittleEndian(bytes.AsSpan(bytes.Length - 6));
        for (int i = 0; i < 2; i++)
            central += 46 + BinaryPrimitives.ReadUInt16LittleEndian(bytes.AsSpan(central + 28))
                + BinaryPrimitives.ReadUInt16LittleEndian(bytes.AsSpan(central + 30))
                + BinaryPrimitives.ReadUInt16LittleEndian(bytes.AsSpan(central + 32));
        bytes[central + 5] = 3;
        var seen = new List<string>();
        using var input = new MemoryStream(bytes);
        using var output = new MemoryStream();
        var report = ArchiveRecovery.Recover(input, output, options: new ArchiveExtractionOptions {
            Links = ArchiveExtractionLink.Skip, MaxExpandedBytes = 1024,
            IncludeFile = path => { seen.Add(path); return path != "docs/large"; }
        });
        Assert.Equal(new[] { "docs/large", "link", "a" }, seen);
        Assert.Equal(new[] { "docs", "docs/large", "link" }, report.ExcludedPaths);
        Assert.Equal("a", Assert.Single(report.Members).Path);
        using var preserved = new MemoryStream();
        ArchiveRecovery.Recover(new MemoryStream(bytes), preserved, options: new ArchiveExtractionOptions {
            Links = ArchiveExtractionLink.Create, IncludeFile = path => path != "docs/large"
        });
        preserved.Position = 0;
        using var repaired = ArchiveReader.Open(preserved);
        Assert.Equal(ArchiveEntryKind.SymbolicLink, repaired.Entries.Single(entry => entry.Path == "link").Kind);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ExcludedBadSizeCannotHideAFollowingRecord(bool reachesTheEndWithoutADirectory) {
        byte[] zip = Write(ArchiveFormat.Zip, ("bad", Text("bad"), 420), ("keep", Text("keep"), 420));
        int second = LocalHeader(zip, "bad");
        zip[second + 6] &= 0xf7;
        int size = int.MaxValue;
        if (reachesTheEndWithoutADirectory) {
            Array.Resize(ref zip, BinaryPrimitives.ReadInt32LittleEndian(zip.AsSpan(zip.Length - 6)));
            size = zip.Length - (second + 30 + BinaryPrimitives.ReadUInt16LittleEndian(zip.AsSpan(second + 26))
                + BinaryPrimitives.ReadUInt16LittleEndian(zip.AsSpan(second + 28)));
        }
        BinaryPrimitives.WriteInt32LittleEndian(zip.AsSpan(second + 18), size);
        using var output = new MemoryStream();
        var report = ArchiveRecovery.Recover(new MemoryStream(zip), output, options: new ArchiveExtractionOptions {
            IncludeFile = path => path != "bad"
        });
        Assert.Equal(new[] { "docs", "bad" }, report.ExcludedPaths);
        Assert.Equal("keep", Assert.Single(report.Members).Path);
    }

    [Theory]
    [InlineData(true, ArchiveCompression.Stored)]
    [InlineData(false, ArchiveCompression.Stored)]
    [InlineData(true, ArchiveCompression.Deflate)]
    [InlineData(false, ArchiveCompression.Deflate)]
    public void WithoutDirectoryOnlyVerifiedExtentsCanHideLocalHeaders(bool nested, ArchiveCompression compression) {
        using var source = new MemoryStream();
        // Framework ZipArchive can encode NoCompression as Deflate. Select the wire method explicitly.
        using (var zip = new ZipArchiveWriter(source, new ZipArchiveWriterOptions { Compression = compression, LeaveOpen = true })) {
            zip.AddFile("first", Text("first"), Time);
            zip.AddFile("omit", nested ? Archive(false) : Text("omit"), Time);
            if (!nested) {
                zip.AddFile("keep", Text("keep"), Time);
                zip.AddFile("last", Text("last"), Time);
            }
            zip.Complete();
        }
        byte[] bytes = source.ToArray();
        Array.Resize(ref bytes, BinaryPrimitives.ReadInt32LittleEndian(bytes.AsSpan(bytes.Length - 6)));
        int omit = LocalHeader(bytes, "omit");
        Assert.Equal(compression == ArchiveCompression.Stored ? 0 : 8, bytes[omit + 8]);
        if (!nested) {
            // The false extent ends at a real record. Store also needs matching sizes to reach the CRC check.
            int payload = omit + 30 + BinaryPrimitives.ReadUInt16LittleEndian(bytes.AsSpan(omit + 26))
                + BinaryPrimitives.ReadUInt16LittleEndian(bytes.AsSpan(omit + 28));
            int size = LocalHeader(bytes, "last") - payload;
            BinaryPrimitives.WriteInt32LittleEndian(bytes.AsSpan(omit + 18), size);
            if (compression == ArchiveCompression.Stored)
                BinaryPrimitives.WriteInt32LittleEndian(bytes.AsSpan(omit + 22), size);
        }
        var seen = new List<string>();
        using var output = new MemoryStream();
        var report = ArchiveRecovery.Recover(new MemoryStream(bytes), output, options: new ArchiveExtractionOptions {
            IncludeFile = path => { seen.Add(path); return path != "omit"; }
        });
        Assert.Equal(nested ? new[] { "first", "omit" } : new[] { "first", "omit", "keep", "last" }, seen);
        Assert.Equal("omit", Assert.Single(report.ExcludedPaths));
        Assert.Equal(seen.Where(path => path != "omit"), report.Members.Select(member => member.Path));
    }

    [Theory]
    [InlineData(false, true, false)]
    [InlineData(true, false, false)]
    [InlineData(true, true, false)]
    [InlineData(true, false, true)]
    [InlineData(true, true, true)]
    public void ExcludedExtentRequiresVerifiedChecksumEvenAboveEntryLimit(bool deflate, bool descriptor, bool corrupt) {
        using var inner = new MemoryStream();
        using (var zip = new ZipArchiveWriter(inner, leaveOpen: true)) {
            zip.AddFile("keep", new byte[] { 42 }, Time);
            zip.Complete();
        }
        byte[] bytes = inner.ToArray();
        uint crc = OfficeIMO.Drawing.OfficeCrc32.Compute(bytes, 0, bytes.Length);
        if (corrupt) crc ^= 1;
        using var source = new MemoryStream();
        using var writer = new BinaryWriter(source, Encoding.ASCII, leaveOpen: true);
        writer.Write(0x04034b50);
        writer.Write((ushort)20);
        writer.Write((ushort)(descriptor ? 8 : 0));
        writer.Write((ushort)(deflate ? 8 : 0));
        writer.Write(0);
        int packed = bytes.Length + (deflate ? 5 : 0);
        writer.Write(descriptor ? 0u : crc);
        writer.Write(descriptor ? 0 : packed);
        writer.Write(descriptor ? 0 : bytes.Length);
        writer.Write(1);
        writer.Write((byte)'x');
        if (deflate) {
            // A final uncompressed Deflate block keeps the nested local header visible to a rescan.
            writer.Write((byte)1);
            writer.Write(checked((ushort)bytes.Length));
            writer.Write(unchecked((ushort)~bytes.Length));
        }
        writer.Write(bytes);
        if (descriptor) {
            writer.Write(0x08074b50);
            writer.Write(crc);
            writer.Write(packed);
            writer.Write(bytes.Length);
        }
        source.Position = 0;
        var seen = new List<string>();
        using var output = new MemoryStream();
        var report = ArchiveRecovery.Recover(source, output, options: new ArchiveExtractionOptions {
            MaxEntryBytes = 8, IncludeFile = path => { seen.Add(path); return path != "x"; }
        });
        Assert.Equal("x", Assert.Single(report.ExcludedPaths));
        Assert.Equal(corrupt ? new[] { "x", "keep" } : new[] { "x" }, seen);
        if (corrupt) Assert.Equal("keep", Assert.Single(report.Members).Path);
        else Assert.Empty(report.Members);
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(false, true)]
    [InlineData(true, true)]
    public void SkippedAndRejectedDeflateMembersCountTowardTheSharedExpansionLimit(bool selected, bool damaged) {
        const int size = 4096;
        using var source = new MemoryStream();
        using (var zip = new ZipArchiveWriter(source, new ZipArchiveWriterOptions { Compression = ArchiveCompression.Deflate, LeaveOpen = true })) {
            zip.AddFile("member", new byte[size], Time);
            zip.Complete();
        }
        byte[] bytes = source.ToArray();
        Array.Resize(ref bytes, BinaryPrimitives.ReadInt32LittleEndian(bytes.AsSpan(bytes.Length - 6)));
        int header = LocalHeader(bytes, "member");
        Assert.Equal(8, bytes[header + 8]);
        // A wrong declared size is found only after the data has been decoded.
        if (damaged) BinaryPrimitives.WriteInt32LittleEndian(bytes.AsSpan(header + 22), size + 1);
        ArchiveOperationBudget Recover(long limit) {
            var budget = new ArchiveOperationBudget(new ArchiveOperationLimits { MaxExpandedBytes = limit });
            var report = ArchiveRecovery.Recover(new MemoryStream(bytes), new MemoryStream(), options: new ArchiveExtractionOptions {
                OperationBudget = budget, IncludeFile = _ => selected
            });
            Assert.Empty(report.Members);
            Assert.Equal(selected ? 0 : 1, report.ExcludedPaths.Count);
            return budget;
        }

        Assert.Throws<OfficeLimitExceededException>(() => Recover(size - 1));
        Assert.Equal(size, Recover(size).Usage.ExpandedBytes);
    }

    [Fact]
    public void FilteredTarLinksLeaveNoGapAndAreNotOfferedTwice() {
        using var source = new MemoryStream();
        using (var writer = ArchiveWriter.Create(source, ArchiveFormat.Tar, new ArchiveWriterOptions { LeaveOpen = true })) {
            writer.Add(ArchiveWriteEntry.File("target", Text("test"), Time));
            writer.Add(ArchiveWriteEntry.SymbolicLink("link", "target", Time));
            writer.Add(ArchiveWriteEntry.File("last", Text("end"), Time));
            writer.Complete();
        }
        source.Position = 0;
        using var output = new MemoryStream();
        var paths = new List<string>();
        var report = ArchiveRecovery.Recover(source, output, options: new ArchiveExtractionOptions {
            IncludeFile = path => { paths.Add(path); return path != "link"; }
        });
        Assert.Equal(new[] { "target", "link", "last" }, paths);
        Assert.Equal("link", Assert.Single(report.ExcludedPaths));
        Assert.Equal(new[] { "target", "last" }, report.Members.Select(member => member.Path));
        Assert.DoesNotContain(report.SkippedRanges, range => range.Offset < report.Members[1].Offset);
    }

    private static int LocalHeader(byte[] zip, string name) {
        byte[] needle = Encoding.UTF8.GetBytes(name);
        for (int index = 0; index + 30 + needle.Length <= zip.Length; index++)
            if (BinaryPrimitives.ReadUInt32LittleEndian(zip.AsSpan(index)) == 0x04034b50
                && zip.AsSpan(index + 30, needle.Length).SequenceEqual(needle)) return index;
        throw new InvalidOperationException(name);
    }

    private static (ArchiveRecoveryResult Report, Dictionary<string, byte[]> Files, ArchiveReader Inspection) Recover(byte[] damaged,
        ArchiveFormat? format = null) {
        var repaired = new MemoryStream();
        ArchiveRecoveryResult report = ArchiveRecovery.Recover(new MemoryStream(damaged), repaired, format);
        repaired.Position = 0;
        ArchiveReader inspection = ArchiveReader.Open(repaired);
        var files = inspection.ReadFiles().ToDictionary(file => file.Entry.Path, file => file.Bytes.ToArray());
        return (report, files, inspection);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ArchiveWithoutItsCentralDirectoryRecoversEveryMember(bool descriptors) {
        byte[] zip = Archive(descriptors);
        int third = LocalHeader(zip, "third.txt");
        int directory = (int)BinaryPrimitives.ReadUInt32LittleEndian(zip.AsSpan(zip.Length - 22 + 16));
        byte[] damaged = zip.AsSpan(0, directory).ToArray();

        var (report, files, inspection) = Recover(damaged);
        using (inspection) {
            Assert.Equal(new[] { "docs", "docs/first.txt", "docs/second.txt", "third.txt" }, report.Members.Select(member => member.Path));
            Assert.Equal(ArchiveEntryKind.Directory, report.Members[0].Kind);
            Assert.Equal(third, report.Members[3].Offset);
            Assert.Empty(report.SkippedRanges);
            Assert.Equal(Text("second"), files["docs/second.txt"]);
            Assert.Equal(Text("third"), files["third.txt"]);
            Assert.Equal(Time, inspection.Entries.Single(entry => entry.Path == "third.txt").LastWriteTime);
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void StoredRecoveryRequiresBothSizesAndChecksumAcrossScanWindows(bool wide) {
        byte[] content = new byte[65539];
        "PK\x03\x04"u8.CopyTo(content.AsSpan(65534));
        using var source = new MemoryStream();
        using var writer = new BinaryWriter(source, Encoding.ASCII, leaveOpen: true);
        writer.Write(0x04034b50);
        writer.Write((ushort)(wide ? 45 : 20));
        writer.Write((ushort)8);
        writer.Write(new byte[18]);
        writer.Write(1);
        writer.Write((byte)'a');
        writer.Write(content);
        writer.Write(0x08074b50);
        writer.Write(OfficeIMO.Drawing.OfficeCrc32.Compute(content, 0, content.Length));
        for (int i = 0; i < 2; i++) {
            if (wide) writer.Write(content.LongLength);
            else writer.Write(content.Length);
        }
        byte[] data = source.ToArray();
        var (report, files, inspection) = Recover(data);
        using (inspection) {
            Assert.Equal(content, files["a"]);
            Assert.Empty(report.SkippedRanges);
        }
        data[data.Length - 1] ^= 1;
        using var damaged = new MemoryStream(data);
        using var output = new MemoryStream();
        Assert.Empty(ArchiveRecovery.Recover(damaged, output, ArchiveFormat.Zip).Members);
    }

    [Fact]
    public void CorruptAndTruncatedMembersAreSkippedWithTheirRanges() {
        byte[] zip = Archive(descriptors: false);
        int second = LocalHeader(zip, "docs/second.txt"), third = LocalHeader(zip, "third.txt");
        zip[second + 30 + "docs/second.txt".Length + zip[second + 28] + 5] ^= 0x55;
        byte[] damaged = zip.AsSpan(0, third + 40).ToArray();

        var (report, files, inspection) = Recover(damaged);
        using (inspection) {
            Assert.Equal(new[] { "docs", "docs/first.txt" }, report.Members.Select(member => member.Path));
            Assert.Equal(Text("first"), files["docs/first.txt"]);
            ArchiveSkippedRange skipped = Assert.Single(report.SkippedRanges);
            Assert.Equal(second, skipped.Offset);
            Assert.Equal(damaged.Length - second, skipped.Length);
        }
    }

    [Fact]
    public void TheOriginalCentralDirectoryIsReportedAfterARecoveredMember() {
        byte[] zip = Archive(descriptors: false);
        int directory = (int)BinaryPrimitives.ReadUInt32LittleEndian(zip.AsSpan(zip.Length - 22 + 16));

        var (report, _, inspection) = Recover(zip);
        using (inspection) {
            Assert.Equal(4, report.Members.Count);
            ArchiveSkippedRange skipped = Assert.Single(report.SkippedRanges);
            Assert.Equal(directory, skipped.Offset);
            Assert.Equal(zip.Length - directory, skipped.Length);
            Assert.Equal("The original central directory.", skipped.Reason);
        }
    }

    [Fact]
    public void RejectedCandidatesCountTowardTheExpansionLimit() {
        byte[] zip = Archive(descriptors: false);
        zip[LocalHeader(zip, "docs/first.txt") + 14] ^= 0xFF;
        long limit = Text("second").Length + Text("third").Length;

        var repaired = new MemoryStream();
        ArchiveRecoveryResult report = ArchiveRecovery.Recover(new MemoryStream(zip), repaired,
            options: new ArchiveExtractionOptions { MaxExpandedBytes = limit });

        // The rejected first member used part of the allowance, so the third no longer fits.
        Assert.Equal(new[] { "docs", "docs/second.txt" }, report.Members.Select(member => member.Path));
    }

    [Fact]
    public void RecoveryStopsAtTheEntryCountLimit() {
        byte[] zip = Archive(descriptors: false);
        Assert.Throws<OfficeLimitExceededException>(() =>
            ArchiveRecovery.Recover(new MemoryStream(zip), new MemoryStream(), options: new ArchiveExtractionOptions { MaxEntryCount = 2 }));
    }

    [Fact]
    public void UnsafePathsAreSkippedAndTheRestIsRecovered() {
        byte[] zip = Archive(descriptors: false);
        int third = LocalHeader(zip, "third.txt");
        "../ab.txt"u8.CopyTo(zip.AsSpan(third + 30)); // same length as "third.txt", so the member still parses

        var (report, files, inspection) = Recover(zip);
        using (inspection) {
            Assert.Equal(new[] { "docs", "docs/first.txt", "docs/second.txt" }, report.Members.Select(member => member.Path));
            Assert.Equal(third, report.SkippedRanges[0].Offset);
            Assert.Contains("unsafe", report.SkippedRanges[0].Reason, StringComparison.OrdinalIgnoreCase);
            Assert.Equal(2, files.Count);
        }
    }

    [Fact]
    public void InputMadeOfFalseSignaturesIsOneSkippedRange() {
        byte[] damaged = Enumerable.Repeat("PK\u0003\u0004"u8.ToArray(), 64 * 1024).SelectMany(bytes => bytes).ToArray();

        var repaired = new MemoryStream();
        ArchiveRecoveryResult report = ArchiveRecovery.Recover(new MemoryStream(damaged), repaired, ArchiveFormat.Zip);

        Assert.Empty(report.Members);
        ArchiveSkippedRange skipped = Assert.Single(report.SkippedRanges);
        Assert.Equal(0, skipped.Offset);
        Assert.Equal(damaged.Length, skipped.Length);
    }

    [Fact]
    public void AMemberRefusedForAParentCollisionDoesNotBlockLaterMembers() {
        using var output = new MemoryStream();
        using (var writer = new ZipArchiveWriter(output, leaveOpen: true)) {
            writer.AddFile("Docs/first.txt", Text("first"), Time);
            writer.AddFile("Xocs/second.txt", Text("refused"), Time);
            writer.AddFile("Docs/second.txt", Text("second"), Time);
            writer.Complete();
        }
        byte[] zip = output.ToArray();
        int refused = LocalHeader(zip, "Xocs/second.txt");
        zip[refused + 30] = (byte)'d'; // the parent now differs from "Docs" only by case

        var (report, files, inspection) = Recover(zip);
        using (inspection) {
            Assert.Equal(new[] { "Docs/first.txt", "Docs/second.txt" }, report.Members.Select(member => member.Path));
            Assert.Equal(Text("second"), files["Docs/second.txt"]);
        }
    }

    [Fact]
    public void RecoveredMembersAreAdmittedToTheSharedOperationBudget() {
        byte[] zip = Archive(descriptors: false);
        var budget = new ArchiveOperationBudget(new ArchiveOperationLimits { MaxEntryCount = 2 });

        Assert.Throws<OfficeLimitExceededException>(() =>
            ArchiveRecovery.Recover(new MemoryStream(zip), new MemoryStream(), options: new ArchiveExtractionOptions { OperationBudget = budget }));
        Assert.Equal(2, budget.Usage.EntryCount);
    }

    private static byte[] Write(ArchiveFormat format, params (string Path, byte[] Content, int Mode)[] files) {
        using var output = new MemoryStream();
        // Stored 7z content, so that a test can damage one member by its bytes.
        ArchiveWriterOptions options = format == ArchiveFormat.SevenZip
            ? new SevenZipArchiveWriterOptions { Compression = ArchiveCompression.Stored, LeaveOpen = true }
            : new ArchiveWriterOptions { LeaveOpen = true };
        using (ArchiveWriter writer = ArchiveWriter.Create(output, format, options)) {
            writer.Add(ArchiveWriteEntry.Directory("docs", Time, 0x1ed));
            foreach (var file in files) writer.Add(ArchiveWriteEntry.File(file.Path, file.Content, Time, file.Mode));
            writer.Complete();
        }
        return output.ToArray();
    }

    private static int Find(byte[] archive, byte[] needle) {
        for (int index = 0; index + needle.Length <= archive.Length; index++)
            if (archive.AsSpan(index, needle.Length).SequenceEqual(needle)) return index;
        throw new InvalidOperationException("The bytes are not in the archive.");
    }

    [Fact]
    public void TarMembersAfterADamagedHeaderAreRecoveredWithTheirModes() {
        byte[] tar = Write(ArchiveFormat.Tar, ("docs/first.txt", Text("first"), 0x1a4), ("docs/second.txt", Text("second"), 0x1a4),
            ("run.sh", Text("third"), 0x1ed));
        int second = Find(tar, "docs/second.txt"u8.ToArray());
        tar[second + 2] ^= 0x20; // the header checksum no longer matches, so a plain read stops here
        Assert.ThrowsAny<IOException>(() => ArchiveReader.Open(new MemoryStream(tar)).Verify());

        var (report, files, inspection) = Recover(tar);
        using (inspection) {
            Assert.Equal(ArchiveFormat.Tar, report.OutputFormat);
            Assert.Equal(new[] { "docs", "docs/first.txt", "run.sh" }, report.Members.Select(member => member.Path));
            Assert.All(report.Members, member => Assert.Equal(ArchiveIntegrityChecks.Structure, member.IntegrityChecks));
            Assert.Equal(Text("third"), files["run.sh"]);
            Assert.Equal(0x1ed, inspection.Entries.Single(entry => entry.Path == "run.sh").UnixMode);
            Assert.Equal(second, report.SkippedRanges[0].Offset);
            Assert.Contains("checksum", report.SkippedRanges[0].Reason, StringComparison.OrdinalIgnoreCase);
            // The damaged member's header and body are one range, ending where the next member starts.
            Assert.Equal(report.Members[2].Offset - second, report.SkippedRanges[0].Length);
            Assert.StartsWith("Zero blocks", report.SkippedRanges[report.SkippedRanges.Count - 1].Reason, StringComparison.Ordinal);
        }
    }

    [Fact]
    public void ATruncatedTarGzipKeepsTheMembersDecodedBeforeTheDamage() {
        var rng = new Random(7);
        byte[] Noise(int length) { var bytes = new byte[length]; rng.NextBytes(bytes); return bytes; }
        byte[] archive = Write(ArchiveFormat.TarGZip, ("docs/first.bin", Noise(64 * 1024), 0x1a4),
            ("docs/second.bin", Noise(64 * 1024), 0x1a4), ("third.bin", Noise(64 * 1024), 0x1a4));
        byte[] damaged = archive.AsSpan(0, archive.Length * 3 / 5).ToArray();

        var (report, files, inspection) = Recover(damaged);
        using (inspection) {
            Assert.Equal(ArchiveFormat.TarGZip, report.OutputFormat);
            Assert.NotNull(report.DecodingError);
            Assert.Equal(new[] { "docs", "docs/first.bin" }, report.Members.Select(member => member.Path));
            Assert.Equal(64 * 1024, files["docs/first.bin"].Length);
            Assert.Contains(report.SkippedRanges, range => range.Reason.IndexOf("truncated", StringComparison.OrdinalIgnoreCase) >= 0);
        }
    }

    [Fact]
    public void SevenZipMembersThatFailVerificationAreListedAndTheRestRecovered() {
        byte[] archive = Write(ArchiveFormat.SevenZip, ("docs/first.txt", Text("first"), 0x1a4),
            ("docs/second.txt", Text("second"), 0x1a4), ("third.txt", Text("third"), 0x1a4));
        archive[Find(archive, Text("second")) + 100] ^= 0x01;

        var (report, files, inspection) = Recover(archive);
        using (inspection) {
            Assert.Equal(ArchiveFormat.Zip, report.OutputFormat);
            Assert.Equal(new[] { "docs", "docs/first.txt", "third.txt" }, report.Members.Select(member => member.Path));
            Assert.All(report.Members.Where(member => member.Kind == ArchiveEntryKind.File),
                member => Assert.True(member.IntegrityChecks.HasFlag(ArchiveIntegrityChecks.Checksum)));
            ArchiveSkippedMember skipped = Assert.Single(report.SkippedMembers);
            Assert.Equal("docs/second.txt", skipped.Path);
            Assert.Equal(Text("third"), files["third.txt"]);
            Assert.Empty(report.SkippedRanges);
        }
    }

    [Fact]
    public void ASingleCompressedFileIsNotAnArchiveToRecover() {
        var compressed = new MemoryStream();
        ArchiveCodec.Compress(new MemoryStream(Text("plain")), compressed, ArchiveCompression.GZip);
        Assert.Throws<NotSupportedException>(() => ArchiveRecovery.Recover(new MemoryStream(compressed.ToArray()), new MemoryStream()));
    }

    [Fact]
    public void RecoveryHonorsTheAllowedFormats() {
        byte[] zip = Archive(descriptors: false);
        var options = new ArchiveExtractionOptions { AllowedFormats = new[] { ArchiveFormat.Tar } };
        Assert.Throws<NotSupportedException>(() => ArchiveRecovery.Recover(new MemoryStream(zip), new MemoryStream(), options: options));
        // A compressed TAR is allowed by its TAR name, as extraction checks it, not by its compression wrapper.
        byte[] tarGz = Write(ArchiveFormat.TarGZip, ("first.txt", Text("first"), 0x1a4));
        Assert.Throws<NotSupportedException>(() => ArchiveRecovery.Recover(new MemoryStream(tarGz), new MemoryStream(),
            options: new ArchiveExtractionOptions { AllowedFormats = new[] { ArchiveFormat.GZip } }));
        ArchiveRecovery.Recover(new MemoryStream(tarGz), new MemoryStream(),
            options: new ArchiveExtractionOptions { AllowedFormats = new[] { ArchiveFormat.TarGZip } });
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ACompressedTarWithADamagedFirstHeaderRecoversTheMembersAfterIt(bool named) {
        byte[] tar = Write(ArchiveFormat.Tar, ("first.txt", Text("first"), 0x1a4), ("second.txt", Text("second"), 0x1a4));
        tar[2] ^= 0x20; // the directory header that opens the archive no longer matches its checksum
        var compressed = new MemoryStream();
        ArchiveCodec.Compress(new MemoryStream(tar), compressed, ArchiveCompression.GZip);

        var (report, files, inspection) = Recover(compressed.ToArray(), named ? ArchiveFormat.TarGZip : null);
        using (inspection) {
            Assert.Equal(ArchiveFormat.TarGZip, report.OutputFormat);
            Assert.Equal(new[] { "first.txt", "second.txt" }, report.Members.Select(member => member.Path));
            Assert.Equal(Text("second"), files["second.txt"]);
        }
    }

    [Fact]
    public void ATruncatedTarGzipKeepsASmallMemberDecodedBeforeTheDamage() {
        var noise = new byte[24 * 1024];
        new Random(11).NextBytes(noise);
        byte[] archive = Write(ArchiveFormat.TarGZip, ("first.txt", Text("first"), 0x1a4), ("second.bin", noise, 0x1a4));
        byte[] damaged = archive.AsSpan(0, archive.Length / 2).ToArray();

        var (report, files, inspection) = Recover(damaged);
        using (inspection) {
            Assert.NotNull(report.DecodingError);
            Assert.Equal(new[] { "docs", "first.txt" }, report.Members.Select(member => member.Path));
            Assert.Equal(Text("first"), files["first.txt"]);
        }
    }

    [Fact]
    public void TarLinksThatTheRepairedArchiveCannotStoreAreSkippedAndTheScanContinues() {
        using var output = new MemoryStream();
        using (ArchiveWriter writer = ArchiveWriter.Create(output, ArchiveFormat.Tar, new ArchiveWriterOptions { LeaveOpen = true })) {
            writer.Add(ArchiveWriteEntry.File("Readme", Text("readme"), Time));
            writer.Add(ArchiveWriteEntry.SymbolicLink("empty-link", "x", Time));
            writer.Add(ArchiveWriteEntry.HardLink("case-link", "Readme", Time));
            writer.Add(ArchiveWriteEntry.File("last.txt", Text("last"), Time));
            writer.Complete();
        }
        byte[] tar = output.ToArray();
        SetLinkName(tar, Find(tar, "empty-link"u8.ToArray()), "");
        // The TAR writer matches hard-link targets exactly, so a target that differs only by case is not the recovered file.
        SetLinkName(tar, Find(tar, "case-link"u8.ToArray()), "README");

        var (report, files, inspection) = Recover(tar);
        using (inspection) {
            Assert.Equal(new[] { "Readme", "last.txt" }, report.Members.Select(member => member.Path));
            Assert.Equal(Text("last"), files["last.txt"]);
        }
    }

    [Fact]
    public void PlainTarMembersAreChargedToTheSharedOperationBudget() {
        byte[] tar = Write(ArchiveFormat.Tar, ("first.txt", Text("first"), 0x1a4));
        var budget = new ArchiveOperationBudget(new ArchiveOperationLimits { MaxSelectedBytes = 0 });

        Assert.Throws<OfficeLimitExceededException>(() =>
            ArchiveRecovery.Recover(new MemoryStream(tar), new MemoryStream(), options: new ArchiveExtractionOptions { OperationBudget = budget }));
    }

    [Fact]
    public void ListedArchivesMeasureTheCompressionRatioAgainstTheirInput() {
        var noise = new byte[16 * 1024];
        new Random(3).NextBytes(noise);
        byte[] archive = Write(ArchiveFormat.SevenZip, ("noise.bin", noise, 0x1a4));

        var report = ArchiveRecovery.Recover(new MemoryStream(archive), new MemoryStream(),
            options: new ArchiveExtractionOptions { MaxCompressionRatio = 10 });
        Assert.Contains(report.Members, member => member.Path == "noise.bin");
    }

    [Fact]
    public void ASolidLegacyRarChainIsDecodedOnceMoreAfterVerification() {
        string path = Path.Combine(AppContext.BaseDirectory, "Fixtures", "IndependentRarLegacy", "solid-v29", "native-s-full.rar");
        var verifying = new ArchiveOperationBudget();
        using (var reader = ArchiveReader.Open(path, new ArchiveReaderOptions { OperationBudget = verifying })) reader.Verify();
        var recovering = new ArchiveOperationBudget();

        using (var source = File.OpenRead(path))
            Assert.NotEmpty(ArchiveRecovery.Recover(source, new MemoryStream(),
                options: new ArchiveExtractionOptions { OperationBudget = recovering }).Members);
        Assert.Equal(2 * verifying.Usage.ExpandedBytes, recovering.Usage.ExpandedBytes);
    }

    [Fact]
    public void SparseHolesInACompressedTarAreChargedToTheSharedOperationBudget() {
        string path = Path.Combine(AppContext.BaseDirectory, "Fixtures", "IndependentTarSparse", "native-1.0-wrapped.tar.gz");
        var reading = new ArchiveOperationBudget();
        using (var reader = ArchiveReader.Open(path, new ArchiveReaderOptions { OperationBudget = reading }))
            foreach (var _ in reader.ReadFiles()) { }
        var recovering = new ArchiveOperationBudget();

        using (var source = File.OpenRead(path))
            Assert.NotEmpty(ArchiveRecovery.Recover(source, new MemoryStream(),
                options: new ArchiveExtractionOptions { OperationBudget = recovering }).Members);
        // Recovery stages the TAR and copies every member, as reading every member does.
        Assert.Equal(reading.Usage.ExpandedBytes, recovering.Usage.ExpandedBytes);
    }

    [Fact]
    public void PlainTarRecoveryHonorsTheDecompressionWorkLimit() {
        byte[] tar = Write(ArchiveFormat.Tar, ("first.txt", Text("first"), 0x1a4));

        Assert.Throws<OfficeLimitExceededException>(() => ArchiveRecovery.Recover(new MemoryStream(tar), new MemoryStream(),
            options: new ArchiveExtractionOptions { MaxDecompressionWorkBytes = 1 }));
    }

    [Fact]
    public void AnEmptyCompressedTarIsDetectedAndRecoversNothing() {
        using var output = new MemoryStream();
        using (ArchiveWriter writer = ArchiveWriter.Create(output, ArchiveFormat.TarGZip, new ArchiveWriterOptions { LeaveOpen = true })) writer.Complete();

        ArchiveRecoveryResult report = ArchiveRecovery.Recover(new MemoryStream(output.ToArray()), new MemoryStream());
        Assert.Equal(ArchiveFormat.TarGZip, report.SourceFormat);
        Assert.Empty(report.Members);
    }

    [Fact]
    public void CompressedTarRecoveryChecksDiskAllowanceBeforeSpilling() {
        byte[] archive = Write(ArchiveFormat.TarGZip, ("large", new byte[8 * 1024 * 1024], 420));
        var error = Assert.Throws<OfficeLimitExceededException>(() => ArchiveRecovery.Recover(
            new MemoryStream(archive), new MemoryStream(), ArchiveFormat.TarGZip,
            new ArchiveExtractionOptions { MaxTemporaryBytes = 0 }));
        Assert.Equal(nameof(ArchiveReaderOptions.MaxTemporaryBytes), error.LimitName);
    }

    [Fact]
    public void ListedRecoveryHonorsTheTemporaryStorageLimit() {
        byte[] archive = Write(ArchiveFormat.SevenZip, ("first.txt", Text("first"), 0x1a4));

        Assert.Throws<OfficeLimitExceededException>(() => ArchiveRecovery.Recover(new MemoryStream(archive), new MemoryStream(),
            options: new ArchiveExtractionOptions { MaxTemporaryBytes = 0 }));
    }

    [Fact]
    public void TheEntryCountLimitSpansTarResynchronization() {
        byte[] tar = Write(ArchiveFormat.Tar, ("first", Text("first"), 0x1a4), ("second", Text("second"), 0x1a4),
            ("third", Text("third"), 0x1a4));
        // Two device members, which recovery skips, either side of a damaged header.
        SetField(tar, Find(tar, "first"u8.ToArray()), 156, "3");
        tar[Find(tar, "second"u8.ToArray()) + 148] ^= 0x01;
        SetField(tar, Find(tar, "third"u8.ToArray()), 156, "3");

        Assert.Throws<OfficeLimitExceededException>(() => ArchiveRecovery.Recover(new MemoryStream(tar), new MemoryStream(),
            options: new ArchiveExtractionOptions { MaxEntryCount = 2 }));
    }

    [Fact]
    public void TheArchiveRootHeaderIsReportedAsASkippedRange() {
        byte[] tar = Write(ArchiveFormat.Tar, ("first.txt", Text("first"), 0x1a4));
        SetField(tar, 0, 0, "./", 100); // the leading "docs/" directory header now names the archive's root

        var (report, _, inspection) = Recover(tar);
        using (inspection) {
            Assert.Equal(new[] { "first.txt" }, report.Members.Select(member => member.Path));
            Assert.Equal(0, report.SkippedRanges[0].Offset);
            Assert.Equal(512, report.SkippedRanges[0].Length);
        }
    }

    [Fact]
    public void CompressedTarDecodingAndCopyingShareOneWorkLimit() {
        var content = new byte[1024 * 1024];
        new Random(5).NextBytes(content);
        byte[] archive = Write(ArchiveFormat.TarGZip, ("noise.bin", content, 0x1a4));
        var measured = new ArchiveOperationBudget();
        long decoding;
        using (var reader = ArchiveReader.Open(new MemoryStream(archive), new ArchiveReaderOptions { OperationBudget = measured })) {
            decoding = measured.Usage.DecompressionWorkBytes;
            reader.ReadFiles().ToList();
        }
        // Decoding the stream and copying the member each fit this limit, but not together.
        long limit = (decoding + measured.Usage.DecompressionWorkBytes) / 2;
        Assert.True(limit > decoding && limit > content.Length);
        Assert.Throws<OfficeLimitExceededException>(() =>
            ArchiveReader.Open(new MemoryStream(archive), new ArchiveReaderOptions { MaxDecompressionWorkBytes = limit }).ReadFiles().ToList());

        Assert.Throws<OfficeLimitExceededException>(() => ArchiveRecovery.Recover(new MemoryStream(archive), new MemoryStream(),
            options: new ArchiveExtractionOptions { MaxDecompressionWorkBytes = limit }));
    }

    [Fact]
    public void ADamagedGzipMemberChargesItsMeasurementAndEachReplay() {
        // A gzip header, then empty non-final stored blocks and no final block: the stream decodes to nothing and is truncated.
        using var input = new MemoryStream();
        input.Write(new byte[] { 0x1f, 0x8b, 8, 0, 0, 0, 0, 0, 0, 0xff }, 0, 10);
        for (int block = 0; block < 20000; block++) input.Write(new byte[] { 0, 0, 0, 0xff, 0xff }, 0, 5);
        byte[] damaged = input.ToArray();
        var budget = new ArchiveOperationBudget();

        ArchiveRecoveryResult report = ArchiveRecovery.Recover(new MemoryStream(damaged), new MemoryStream(), ArchiveFormat.TarGZip,
            new ArchiveExtractionOptions { OperationBudget = budget });
        Assert.NotNull(report.DecodingError);
        // One measuring pass and two decoding passes each read the compressed stream.
        Assert.True(budget.Usage.DecompressionWorkBytes >= 3L * (damaged.Length - 10), budget.Usage.DecompressionWorkBytes.ToString());
    }

    [Fact]
    public void ATarInAnLz4FrameAfterASkippableFrameIsAllowedAsTarLz4() {
        byte[] tar = Write(ArchiveFormat.TarLz4, ("first.txt", Text("first"), 0x1a4));
        byte[] skippable = { 0x50, 0x2a, 0x4d, 0x18, 4, 0, 0, 0, 1, 2, 3, 4 };
        byte[] archive = skippable.Concat(tar).ToArray();

        ArchiveRecoveryResult report = ArchiveRecovery.Recover(new MemoryStream(archive), new MemoryStream(),
            options: new ArchiveExtractionOptions { AllowedFormats = new[] { ArchiveFormat.TarLz4 } });
        Assert.Equal(ArchiveFormat.TarLz4, report.SourceFormat);
        Assert.Contains(report.Members, member => member.Path == "first.txt");
    }

    [Fact]
    public void ADamagedGzipFileWithoutATarInsideIsNotRecoveredAsAnEmptyTar() {
        using var output = new MemoryStream();
        ArchiveCodec.Compress(new MemoryStream(Text("plain")), output, ArchiveCompression.GZip);
        byte[] gzip = output.ToArray();
        gzip[gzip.Length - 8] ^= 0xff; // the CRC-32 in the trailer no longer matches

        Assert.Throws<NotSupportedException>(() => ArchiveRecovery.Recover(new MemoryStream(gzip), new MemoryStream()));
    }

    [Fact]
    public void ResynchronizingAfterEachDamagedHeaderReadsTheTarAFewTimesAtMost() {
        using var output = new MemoryStream();
        using (ArchiveWriter writer = ArchiveWriter.Create(output, ArchiveFormat.Tar, new ArchiveWriterOptions { LeaveOpen = true })) {
            for (int index = 0; index < 2000; index++) writer.Add(ArchiveWriteEntry.File("f" + index.ToString("D4"), Array.Empty<byte>(), Time));
            writer.Complete();
        }
        byte[] tar = output.ToArray();
        for (int index = 1; index < 2000; index += 2) tar[index * 512 + 148] ^= 0x01; // every other header fails its checksum
        var source = new CountingStream(tar);

        ArchiveRecoveryResult report = ArchiveRecovery.Recover(source, new MemoryStream());
        Assert.Equal(1000, report.Members.Count);
        Assert.True(source.BytesRead <= 8L * tar.Length, source.BytesRead.ToString());
    }

    [Fact]
    public void AnOversizedListedMemberIsSkipped() {
        byte[] archive = Write(ArchiveFormat.SevenZip, ("large.txt", new byte[] { 1, 2 }, 0x1a4), ("small.txt", new byte[] { 3 }, 0x1a4));

        ArchiveRecoveryResult report = ArchiveRecovery.Recover(new MemoryStream(archive), new MemoryStream(),
            options: new ArchiveExtractionOptions { MaxEntryBytes = 1 });
        Assert.Contains(report.Members, member => member.Path == "small.txt");
        Assert.Equal(new[] { "large.txt" }, report.SkippedMembers.Select(member => member.Path));
    }

    [Fact]
    public void SkippedListedMembersFollowDirectoryOrder() {
        using var output = new MemoryStream();
        using (ArchiveWriter writer = ArchiveWriter.Create(output, ArchiveFormat.Cpio,
                   new CpioArchiveWriterOptions { Format = CpioArchiveFormat.Crc, LeaveOpen = true })) {
            writer.Add(ArchiveWriteEntry.File("Docs/first.txt", Text("first"), Time));
            writer.Add(ArchiveWriteEntry.File("Xocs/second.txt", Text("second"), Time));
            writer.Add(ArchiveWriteEntry.File("last.txt", Text("last"), Time));
            writer.Complete();
        }
        byte[] cpio = output.ToArray();
        cpio[Find(cpio, "Xocs/second.txt"u8.ToArray())] = (byte)'d'; // collides with "Docs" when written to ZIP
        cpio[Find(cpio, "last line"u8.ToArray())] ^= 0x20; // fails the per-file sum

        ArchiveRecoveryResult report = ArchiveRecovery.Recover(new MemoryStream(cpio), new MemoryStream());
        Assert.Equal(new[] { "docs/second.txt", "last.txt" }, report.SkippedMembers.Select(member => member.Path));
    }

    [Fact]
    public void AZipNameTooLongForTheRepairedArchiveIsSkippedAndTheScanContinues() {
        string name = string.Join("/", Enumerable.Repeat(new string('n', 100), 400));
        using var output = new MemoryStream();
        using (var writer = new ZipArchiveWriter(output, new ZipArchiveWriterOptions { MaxPathLength = 100000, MaxPathDepth = 1000 },
                   leaveOpen: true)) {
            writer.AddFile(name, Text("long"), Time);
            writer.AddFile("last.txt", Text("last"), Time);
            writer.Complete();
        }
        byte[] zip = output.ToArray();
        int header = LocalHeader(zip, name);
        zip[header + 7] &= 0xf7; // a legacy name, so each byte below becomes two UTF-8 bytes
        for (int index = 0; index < name.Length; index++)
            if (name[index] == 'n') zip[header + 30 + index] = 0x82; // "é" in code page 437

        ArchiveRecoveryResult report = ArchiveRecovery.Recover(new MemoryStream(zip), new MemoryStream(),
            options: new ArchiveExtractionOptions { MaxPathLength = 100000, MaxPathDepth = 1000, ZipLegacyCodePage = 437 },
            writerOptions: new ArchiveWriterOptions { MaxPathLength = 100000, MaxPathDepth = 1000 });
        Assert.Equal(new[] { "last.txt" }, report.Members.Select(member => member.Path));
        Assert.Equal("The path is too long for a ZIP member name.", report.SkippedRanges[0].Reason);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void AnOversizedDirectoryDoesNotStopRecoveryOrRereadLocalHeaders(bool aliases) {
        const int records = 500;
        // Every record names the one local header with its 60 KB extra field, or there is a directory larger than the limit.
        byte[] extra = new byte[60_000];
        BinaryPrimitives.WriteUInt16LittleEndian(extra, 0x7777);
        BinaryPrimitives.WriteUInt16LittleEndian(extra.AsSpan(2), (ushort)(extra.Length - 4));
        byte[] zip = ArchiveZipUnicodePathTests.StoredZip(Encoding.ASCII.GetBytes("a.txt"), aliases ? Array.Empty<byte>() : extra, extra);
        int central = ArchiveZipInspectionTests.Central(zip), size = zip.Length - 22 - central, count = aliases ? records : 1;
        byte[] end = zip.AsSpan(zip.Length - 22).ToArray();
        BinaryPrimitives.WriteUInt16LittleEndian(end.AsSpan(8), (ushort)count);
        BinaryPrimitives.WriteUInt16LittleEndian(end.AsSpan(10), (ushort)count);
        BinaryPrimitives.WriteInt32LittleEndian(end.AsSpan(12), size * count);
        byte[] archive = zip.Take(central).Concat(Enumerable.Repeat(zip.Skip(central).Take(size), count).SelectMany(record => record)).Concat(end).ToArray();
        using var input = new CountingStream(archive);
        int limit = aliases ? 200_000 : 60_040;

        ArchiveRecoveryResult report = ArchiveRecovery.Recover(input, new MemoryStream(),
            options: new ArchiveExtractionOptions { MaxMetadataBytes = limit });

        Assert.Equal("a.txt", Assert.Single(report.Members).Path);
        Assert.InRange(input.BytesRead, archive.Length, 10L * archive.Length + limit);
    }

    private sealed class CountingStream : MemoryStream {
        internal CountingStream(byte[] bytes) : base(bytes) { }
        internal long BytesRead { get; private set; }
        public override int Read(byte[] buffer, int offset, int count) {
            int read = base.Read(buffer, offset, count);
            BytesRead += read;
            return read;
        }
    }

    [Theory]
    [InlineData(ArchiveContainer.Cpio)]
    [InlineData(ArchiveContainer.Iso9660)]
    public void SymbolicLinksOfListedFormatsAreKept(ArchiveContainer container) {
        using var source = new MemoryStream();
        using (ArchiveWriter writer = ArchiveWriter.Create(source, container == ArchiveContainer.Cpio ? ArchiveFormat.Cpio : ArchiveFormat.Iso9660,
            new ArchiveWriterOptions { LeaveOpen = true })) {
            writer.Add(ArchiveWriteEntry.SymbolicLink("link", "target", Time));
            writer.Complete();
        }
        source.Position = 0;
        using var output = new MemoryStream();

        ArchiveRecoveryResult result = ArchiveRecovery.Recover(source, output);

        Assert.Empty(result.SkippedMembers);
        Assert.Equal(ArchiveEntryKind.SymbolicLink, Assert.Single(result.Members).Kind);
    }

    [Fact]
    public void ALinkThatFailsItsChecksumIsReported() {
        using var source = new MemoryStream();
        using (ArchiveWriter writer = ArchiveWriter.Create(source, ArchiveFormat.Cpio, new CpioArchiveWriterOptions { Format = CpioArchiveFormat.Crc })) {
            writer.Add(ArchiveWriteEntry.SymbolicLink("good", "target", Time));
            writer.Add(ArchiveWriteEntry.SymbolicLink("damaged", "target", Time));
            writer.Complete();
        }
        byte[] archive = source.ToArray();
        archive[archive.AsSpan().LastIndexOf(Encoding.ASCII.GetBytes("target"))] = (byte)'x';

        ArchiveRecoveryResult result = ArchiveRecovery.Recover(new MemoryStream(archive), new MemoryStream());

        Assert.Equal("good", Assert.Single(result.Members).Path);
        Assert.Equal("damaged", Assert.Single(result.SkippedMembers).Path);
        using var reader = ArchiveReader.Open(new MemoryStream(archive));
        Assert.Equal(ArchiveVerificationStatus.Invalid, reader.Verify().Members[1].Status);
    }

    private static void SetLinkName(byte[] tar, int header, string target) => SetField(tar, header, 157, target, 100);

    /// <summary>Writes an ASCII header field and recomputes the header checksum.</summary>
    private static void SetField(byte[] tar, int header, int offset, string value, int length = 0) {
        Array.Clear(tar, header + offset, Math.Max(length, value.Length));
        Encoding.ASCII.GetBytes(value).CopyTo(tar, header + offset);
        for (int index = 148; index < 156; index++) tar[header + index] = (byte)' ';
        int sum = 0;
        for (int index = 0; index < 512; index++) sum += tar[header + index];
        Encoding.ASCII.GetBytes(Convert.ToString(sum, 8).PadLeft(6, '0') + "\0 ").CopyTo(tar, header + 148);
    }
}
