using System.Buffers.Binary;
using System.Text;

namespace OfficeIMO.Archives.Tests;

/// <summary>Recovery keeps every member that decodes and matches its CRC-32, and accounts for every other input byte.</summary>
public sealed class ZipArchiveRecoveryTests {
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

    private static (ZipRecoveryReport Report, Dictionary<string, byte[]> Files, ArchiveInspection Inspection) Recover(byte[] damaged) {
        var repaired = new MemoryStream();
        ZipRecoveryReport report = ZipArchiveRecovery.Recover(new MemoryStream(damaged), repaired);
        repaired.Position = 0;
        ArchiveInspection inspection = ArchiveInspector.Open(repaired);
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
            Assert.True(report.Members[0].IsDirectory);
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
            ZipSkippedRange skipped = Assert.Single(report.SkippedRanges);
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
            ZipSkippedRange skipped = Assert.Single(report.SkippedRanges);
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
        ZipRecoveryReport report = ZipArchiveRecovery.Recover(new MemoryStream(zip), repaired,
            new ArchiveExtractionOptions { MaxExpandedBytes = limit });

        // The rejected first member used part of the allowance, so the third no longer fits.
        Assert.Equal(new[] { "docs", "docs/second.txt" }, report.Members.Select(member => member.Path));
    }

    [Fact]
    public void RecoveryStopsAtTheEntryCountLimit() {
        byte[] zip = Archive(descriptors: false);
        Assert.Throws<OfficeInspectionResourceLimitException>(() =>
            ZipArchiveRecovery.Recover(new MemoryStream(zip), new MemoryStream(), new ArchiveExtractionOptions { MaxEntryCount = 2 }));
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
        ZipRecoveryReport report = ZipArchiveRecovery.Recover(new MemoryStream(damaged), repaired);

        Assert.Empty(report.Members);
        ZipSkippedRange skipped = Assert.Single(report.SkippedRanges);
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
            ZipArchiveRecovery.Recover(new MemoryStream(zip), new MemoryStream(), new ArchiveExtractionOptions { OperationBudget = budget }));
        Assert.Equal(2, budget.Usage.EntryCount);
    }
}
