namespace OfficeIMO.Archives.Tests;

public sealed partial class Rar5ArchiveTests {
    private const string SolidAesPassword = "Archive-fixture-2026";
    private const string SolidAesUnicodePassword = "Za\u017c\u00f3\u0142\u0107-\u9375-\U0001f642";
    private const string SolidAesContinuationHash = "a12295734b95fe3cfccf42f689567f418415a861234523c48523c63e8545ea24";
    private const string SolidAesResetHash = "aaed5ab651f06f69969359790e212b67dd624caf07848c6b24566f70b96da110";

    [Theory]
    [InlineData("data-crc-solid", false)]
    [InlineData("data-blake-solid", true)]
    [InlineData("headers-crc-solid", false)]
    [InlineData("headers-blake-solid", true)]
    public void ReadsAnEncryptedSolidContinuationAndIndependentGroup(string archive, bool useUnicodePassword) {
        using var source = SolidAesFixture(archive);
        using var inspection = ArchiveReader.Open(source, new ArchiveReaderOptions { Password = useUnicodePassword ? SolidAesUnicodePassword : SolidAesPassword });
        Assert.Equal(new[] { "a.bin", "b.bin", "c.bin" }, inspection.Entries.Select(entry => entry.RawName));
        int[] requested = { 2, 1 };

        ArchiveReadPlan plan = inspection.PlanRead(requested);
        using ArchiveReadBatch result = inspection.ReadMembers(requested, plan.SelectedBytes, ArchiveMemberStorage.TemporaryFile);

        Assert.Equal(61_653, plan.SelectedBytes);
        Assert.Equal(118_650, plan.DecodedBytes);
        Assert.Equal(plan.DecodedBytes, result.DecodedBytes);
        Assert.Collection(result.Members,
            member => {
                Assert.Equal("c.bin", member.Entry.RawName);
                Assert.Equal(SolidAesResetHash, Sha256(member.Content));
            },
            member => {
                Assert.Equal("b.bin", member.Entry.RawName);
                Assert.Equal(SolidAesContinuationHash, Sha256(member.Content));
            });
    }

    [Theory]
    [InlineData(null, ArchiveVerificationStatus.PasswordRequired)]
    [InlineData("incorrect", ArchiveVerificationStatus.PasswordRejected)]
    public void EncryptedSolidContinuationRequiresCredentialsBeforePublication(string? password, ArchiveVerificationStatus status) {
        using var source = SolidAesFixture("data-crc-solid");
        using var inspection = ArchiveReader.Open(source, new ArchiveReaderOptions { Password = password });
        using var output = new MemoryStream();
        output.WriteByte(42);

        var error = Assert.Throws<OfficePasswordException>(() => inspection.CopyTo(1, output));

        Assert.Equal(password != null ? OfficePasswordFailureReason.Incorrect : OfficePasswordFailureReason.Required, error.Reason);
        if (password != null) Assert.Equal("a.bin", error.EntryName);
        Assert.Equal(status, Assert.Single(inspection.Verify(new[] { 1 }).Members).Status);
        Assert.Equal(new byte[] { 42 }, output.ToArray());
    }

    [Fact]
    public void CorruptEncryptedSolidPredecessorBlocksDependentOutputButLeavesTheNextGroupReadable() {
        using var fixture = SolidAesFixture("data-crc-solid");
        byte[] sourceBytes = fixture.ToArray();
        // Change only a.bin's keyed unpacked CRC and keep the enclosing primary header valid.
        int crcOffset = Find(sourceBytes, new byte[] { 0xbb, 0xd3, 0x75, 0x15 });
        ReplaceAndRefreshHeader(sourceBytes, crcOffset, new byte[] { 0xba });
        using var source = new MemoryStream(sourceBytes, writable: false);
        using var inspection = ArchiveReader.Open(source, new ArchiveReaderOptions { Password = SolidAesPassword });
        using var output = new MemoryStream();

        var error = Assert.Throws<ArchiveCorruptionException>(() => inspection.CopyTo(1, output));

        Assert.Contains("a.bin", error.Message, StringComparison.Ordinal);
        Assert.Contains("checksum", error.Message, StringComparison.OrdinalIgnoreCase);
        Assert.Equal(0, output.Length);
        using Stream reset = inspection.OpenRead(2);
        Assert.Equal(SolidAesResetHash, Sha256(reset));
    }

    [Fact]
    public void EncryptedSolidContinuationWithoutItsPredecessorIsStructurallyInvalid() {
        using var fixture = SolidAesFixture("data-crc-solid");
        byte[] native = fixture.ToArray();
        // Remove the first header and its complete ciphertext. All other primary headers are byte-identical.
        using var source = new MemoryStream(native.Take(16).Concat(native.Skip(26_688)).ToArray(), writable: false);
        using var inspection = ArchiveReader.Open(source, new ArchiveReaderOptions { Password = SolidAesPassword });
        using var output = new MemoryStream();

        Assert.Equal("b.bin", inspection.Entries[0].RawName);
        var outcome = Assert.Single(inspection.Verify(new[] { 0 }).Members);
        Assert.Equal(ArchiveVerificationStatus.Invalid, outcome.Status);
        Assert.Equal("RAR5_STRUCTURE", outcome.Code);
        var error = Assert.Throws<ArchiveCorruptionException>(() => inspection.CopyTo(0, output));
        Assert.Contains("no preceding compressed group", error.Message, StringComparison.Ordinal);
        Assert.Equal(0, output.Length);
    }

    [Theory]
    [InlineData("headers-crc-solid-services", false, "service")]
    [InlineData("data-crc-solid", true, "trailing")]
    public void EncryptedSolidProfileRejectsUnqualifiedRecords(string archive, bool appendTrailer, string diagnostic) {
        using var fixture = SolidAesFixture(archive);
        byte[] bytes = fixture.ToArray();
        if (appendTrailer) bytes = bytes.Append((byte)0).ToArray();
        using var source = new MemoryStream(bytes, writable: false);
        var options = new ArchiveReaderOptions { Password = SolidAesPassword };

        var error = Assert.Throws<Rar5EncryptionNotSupportedException>(() => ArchiveReader.Open(source, options));

        Assert.Contains(diagnostic, error.Message, StringComparison.OrdinalIgnoreCase);
    }

    private static MemoryStream SolidAesFixture(string name) =>
        new(File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Fixtures", "IndependentRar5Encryption", name + ".rar")), writable: false);
}
