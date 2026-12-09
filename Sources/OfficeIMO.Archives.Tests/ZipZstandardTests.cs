using System.Security.Cryptography;

namespace OfficeIMO.Archives.Tests;

public sealed class ZipZstandardTests {
    private const string PayloadSha256 = "718F85F5F12F67BC4319804DEB58020022291C7359F9B68C2506AF12665D258F";

    [Fact]
    public void ReadsAndPublishesAllVerifiedMembersOfPythonZstandardZip() {
        byte[] zip = ReadFixture();
        var read = ArchiveFormatReader.ReadZip(zip);
        Assert.Equal(PayloadSha256, Sha256(read.Single(member => member.RelativePath == "compressed.txt").Data));
        Assert.Empty(read.Single(member => member.RelativePath == "empty.txt").Data);

        var budget = new ArchiveOperationBudget();
        using var inspection = ArchiveInspector.Open(new MemoryStream(zip), new ArchiveInspectionOptions { OperationBudget = budget });
        Assert.All(inspection.Entries, entry => {
            Assert.Equal(ArchiveCompression.Zstandard, entry.Compression);
            Assert.True(entry.CanRead);
        });
        var plan = inspection.PlanRead(new[] { 1, 0 });
        using (ArchiveReadBatch batch = inspection.ReadMembers(new[] { 1, 0 }, plan.SelectedBytes)) {
            Assert.True(batch.DecompressionWorkBytes > plan.DecompressionWorkBytes);
            Assert.Equal(0, batch.Members[0].Content.Length);
            using var member = new MemoryStream();
            batch.Members[1].Content.CopyTo(member);
            Assert.Equal(PayloadSha256, Sha256(member.ToArray()));
        }
        Assert.All(inspection.Verify().Members, member => Assert.Equal(ArchiveVerificationStatus.Verified, member.Status));
        using var copied = new MemoryStream();
        inspection.CopyTo(0, copied);
        Assert.Equal(PayloadSha256, Sha256(copied.ToArray()));
        Assert.Equal(3 * plan.SelectedBytes, budget.Usage.ExpandedBytes);
        Assert.Equal(inspection.DecompressionWorkBytes, budget.Usage.DecompressionWorkBytes);

        string root = Directory.CreateDirectory(Path.Combine(Path.GetTempPath(), "officeimo-zstd-zip-" + Guid.NewGuid().ToString("N"))).FullName;
        try {
            string output = Path.Combine(root, "extracted");
            using var input = new MemoryStream(zip);
            ArchiveExtractor.Extract(input, output);
            Assert.Equal(PayloadSha256, Sha256(File.ReadAllBytes(Path.Combine(output, "compressed.txt"))));
            Assert.Empty(File.ReadAllBytes(Path.Combine(output, "empty.txt")));

            string edited = Path.Combine(root, "edited.zip");
            File.WriteAllBytes(edited, zip);
            ZipArchiveEditor.Update(edited, edits => edits.Rename(0, "renamed.txt"));
            using var reopened = ArchiveInspector.Open(edited);
            Assert.Equal("renamed.txt", reopened.Entries[0].RawName);
            Assert.Equal(ArchiveCompression.Zstandard, reopened.Entries[0].Compression);
            using var renamed = new MemoryStream();
            reopened.CopyTo(0, renamed);
            Assert.Equal(PayloadSha256, Sha256(renamed.ToArray()));
        } finally { Directory.Delete(root, recursive: true); }
    }

    [Fact]
    public void WrongCrcOnSecondZstandardMemberRollsBackTheWholeExtraction() {
        byte[] zip = ReadFixture();
        byte[] localSignature = { 0x50, 0x4B, 3, 4 }, centralSignature = { 0x50, 0x4B, 1, 2 };
        int secondLocal = FindSignature(zip, localSignature, start: 4);
        int firstCentral = FindSignature(zip, centralSignature);
        int secondCentral = FindSignature(zip, centralSignature, start: firstCentral + 4);
        zip[secondLocal + 14] ^= 1;
        zip[secondCentral + 16] ^= 1;
        string root = Directory.CreateDirectory(Path.Combine(Path.GetTempPath(), "officeimo-zstd-rollback-" + Guid.NewGuid().ToString("N"))).FullName;
        try {
            using var input = new MemoryStream(zip);
            var error = Assert.Throws<ArchiveCorruptionException>(() => ArchiveExtractor.Extract(input, Path.Combine(root, "extracted")));
            Assert.Contains("empty.txt", error.Message, StringComparison.Ordinal);
            Assert.Contains("checksum", error.Message, StringComparison.Ordinal);
            Assert.Empty(Directory.EnumerateFileSystemEntries(root));
        } finally { Directory.Delete(root, recursive: true); }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void CorruptZstandardMemberLeavesTheVerifiedCopyDestinationIntact(bool corruptZipCrc) {
        byte[] zip = ReadFixture();
        if (corruptZipCrc) {
            int central = FindSignature(zip, new byte[] { 0x50, 0x4B, 1, 2 });
            zip[14] ^= 1;
            zip[central + 16] ^= 1;
        } else {
            zip[FindSignature(zip, new byte[] { 0x28, 0xB5, 0x2F, 0xFD })] ^= 1;
        }
        using var inspection = ArchiveInspector.Open(new MemoryStream(zip));
        Assert.True(inspection.Entries[0].CanRead);
        using var destination = new MemoryStream();
        destination.WriteByte(42);
        if (corruptZipCrc) {
            var error = Assert.Throws<ArchiveCorruptionException>(() => inspection.CopyTo(0, destination));
            Assert.Contains("ZIP member checksum", error.Message, StringComparison.Ordinal);
        } else {
            Assert.Throws<ArchiveCorruptionException>(() => inspection.CopyTo(0, destination));
        }
        Assert.Equal(new byte[] { 42 }, destination.ToArray());
        Assert.Equal(ArchiveVerificationStatus.Invalid, Assert.Single(inspection.Verify(new[] { 0 }).Members).Status);
    }

    [Fact]
    public void ZstandardDecoderUsesTheRemainingZipWorkAllowance() {
        byte[] zip = ReadFixture();
        long declaredWork;
        using (var metadata = ArchiveInspector.Open(new MemoryStream(zip)))
            declaredWork = metadata.PlanRead(new[] { 0 }).DecompressionWorkBytes;
        using var inspection = ArchiveInspector.Open(new MemoryStream(zip), new ArchiveInspectionOptions {
            MaxDecompressionWorkBytes = declaredWork
        });

        var failure = Assert.Throws<OfficeInspectionResourceLimitException>(() => inspection.OpenRead(0));

        Assert.Equal(nameof(ArchiveInspectionOptions.MaxDecompressionWorkBytes), failure.LimitName);
        Assert.Equal(declaredWork, inspection.DecompressionWorkBytes);
    }

    private static byte[] ReadFixture() =>
        File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Fixtures", "IndependentZip", "python-zstandard.zip"));

    private static int FindSignature(byte[] bytes, byte[] signature, int start = 0) =>
        Enumerable.Range(start, bytes.Length - signature.Length + 1 - start)
        .First(offset => bytes.AsSpan(offset, signature.Length).SequenceEqual(signature));

    private static string Sha256(byte[] bytes) {
        using var hash = SHA256.Create();
        return BitConverter.ToString(hash.ComputeHash(bytes)).Replace("-", string.Empty);
    }
}
