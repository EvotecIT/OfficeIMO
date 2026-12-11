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
        using (var writer = new ZipArchiveWriter(output, new ZipArchiveWriterOptions { UseDataDescriptors = descriptors }, leaveOpen: true)) {
            writer.AddDirectory("docs", Time);
            writer.AddFile("docs/first.txt", Text("first"), Time);
            writer.AddFile("docs/second.txt", Text("second"), Time);
            writer.AddFile("third.txt", Text("third"), Time);
            writer.Finish();
        }
        return output.ToArray();
    }

    private static int LocalHeader(byte[] zip, string name) {
        byte[] needle = Encoding.UTF8.GetBytes(name);
        for (int index = 0; index + 30 + needle.Length <= zip.Length; index++)
            if (BinaryPrimitives.ReadUInt32LittleEndian(zip.AsSpan(index)) == 0x04034b50
                && zip.AsSpan(index + 30, needle.Length).SequenceEqual(needle)) return index;
        throw new InvalidOperationException(name);
    }

    private static (ArchiveRecoveryReport Report, Dictionary<string, byte[]> Files, ArchiveReader Inspection) Recover(byte[] damaged,
        ArchiveFormat? format = null) {
        var repaired = new MemoryStream();
        ArchiveRecoveryReport report = ArchiveRecovery.Recover(new MemoryStream(damaged), repaired, format);
        repaired.Position = 0;
        ArchiveReader inspection = ArchiveReader.Open(repaired);
        var files = inspection.ReadFiles().ToDictionary(file => file.Entry.Path, file => file.Data.ToArray());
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

    [Fact]
    public void CorruptAndTruncatedMembersAreSkippedWithTheirRanges() {
        byte[] zip = Archive(descriptors: false);
        int second = LocalHeader(zip, "docs/second.txt"), third = LocalHeader(zip, "third.txt");
        zip[second + 30 + "docs/second.txt".Length + 5] ^= 0x55;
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
        ArchiveRecoveryReport report = ArchiveRecovery.Recover(new MemoryStream(zip), repaired,
            options: new ArchiveExtractionOptions { MaxExpandedBytes = limit });

        // The rejected first member used part of the allowance, so the third no longer fits.
        Assert.Equal(new[] { "docs", "docs/second.txt" }, report.Members.Select(member => member.Path));
    }

    [Fact]
    public void RecoveryStopsAtTheEntryCountLimit() {
        byte[] zip = Archive(descriptors: false);
        Assert.Throws<OfficeInspectionResourceLimitException>(() =>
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
        ArchiveRecoveryReport report = ArchiveRecovery.Recover(new MemoryStream(damaged), repaired, ArchiveFormat.Zip);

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
            writer.Finish();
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

        Assert.Throws<OfficeInspectionResourceLimitException>(() =>
            ArchiveRecovery.Recover(new MemoryStream(zip), new MemoryStream(), options: new ArchiveExtractionOptions { OperationBudget = budget }));
        Assert.Equal(2, budget.Usage.EntryCount);
    }

    private static byte[] Write(ArchiveFormat format, params (string Path, byte[] Content, int Mode)[] files) {
        using var output = new MemoryStream();
        using (ArchiveWriter writer = ArchiveWriter.Create(output, format, leaveOpen: true)) {
            writer.Add(ArchiveWriteEntry.Directory("docs", Time, 0x1ed));
            foreach (var file in files) writer.Add(ArchiveWriteEntry.File(file.Path, file.Content, Time, file.Mode));
            writer.Finish();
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
        using (ArchiveWriter writer = ArchiveWriter.Create(output, ArchiveFormat.Tar, leaveOpen: true)) {
            writer.Add(ArchiveWriteEntry.File("Readme", Text("readme"), Time));
            writer.Add(ArchiveWriteEntry.SymbolicLink("empty-link", "x", Time));
            writer.Add(ArchiveWriteEntry.HardLink("case-link", "Readme", Time));
            writer.Add(ArchiveWriteEntry.File("last.txt", Text("last"), Time));
            writer.Finish();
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

        Assert.Throws<OfficeInspectionResourceLimitException>(() =>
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

        Assert.Throws<OfficeInspectionResourceLimitException>(() => ArchiveRecovery.Recover(new MemoryStream(tar), new MemoryStream(),
            options: new ArchiveExtractionOptions { MaxDecompressionWorkBytes = 1 }));
    }

    [Fact]
    public void AnEmptyCompressedTarIsDetectedAndRecoversNothing() {
        using var output = new MemoryStream();
        using (ArchiveWriter writer = ArchiveWriter.Create(output, ArchiveFormat.TarGZip, leaveOpen: true)) writer.Finish();

        ArchiveRecoveryReport report = ArchiveRecovery.Recover(new MemoryStream(output.ToArray()), new MemoryStream());
        Assert.Equal(ArchiveFormat.TarGZip, report.SourceFormat);
        Assert.Empty(report.Members);
    }

    [Fact]
    public void ListedRecoveryHonorsTheTemporaryStorageLimit() {
        byte[] archive = Write(ArchiveFormat.SevenZip, ("first.txt", Text("first"), 0x1a4));

        Assert.Throws<OfficeInspectionResourceLimitException>(() => ArchiveRecovery.Recover(new MemoryStream(archive), new MemoryStream(),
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

        Assert.Throws<OfficeInspectionResourceLimitException>(() => ArchiveRecovery.Recover(new MemoryStream(tar), new MemoryStream(),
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
