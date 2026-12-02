namespace OfficeIMO.Archives.Tests;

public sealed partial class Rar5ArchiveTests {
    private const string SplitAesStarterHash = "0efc90fb646394d16e772a86af51b9d2022f9cddb2acce3fa7c2129ecfadd3a4";

    [Theory]
    [InlineData("data-crc-split")]
    [InlineData("data-blake-split")]
    [InlineData("headers-crc-split")]
    [InlineData("headers-blake-split")]
    public void ReadsAesCiphertextAndIntegrityAcrossUnalignedPhysicalParts(string archive) {
        string[] paths = EncryptedVolumePaths(archive, 4);
        var options = new ArchiveInspectionOptions { Rar5Password = SolidAesPassword };
        using var inspection = ArchiveInspector.OpenRar5Volumes(paths, options);
        int[] requested = { 1, 0 };
        ArchiveReadPlan plan = inspection.PlanRead(requested);
        using ArchiveReadBatch result = inspection.ReadMembersToTemporaryStorage(requested, plan.SelectedBytes);

        Assert.Equal(57_784, plan.DecodedBytes);
        Assert.Collection(result.Members,
            member => {
                Assert.Equal("c.bin", member.Entry.RawName);
                Assert.Equal(SolidAesResetHash, Sha256(member.Content));
            },
            member => {
                Assert.Equal("a.bin", member.Entry.RawName);
                Assert.Equal(SplitAesStarterHash, Sha256(member.Content));
            });
    }

    [Fact]
    public void ExtractsOnlyTheSelectedEncryptedSolidContinuationFromAnOrderedSet() {
        string[] paths = EncryptedVolumePaths("data-crc-solid-split", 6);
        using var output = new ArchiveFixtures();
        var options = new ArchiveExtractionOptions {
            Rar5Password = SolidAesPassword,
            IncludeFile = path => path == "b.bin"
        };

        ArchiveExtractionResult extraction = ArchiveExtractor.ExtractRar5Volumes(paths, output.Destination, options);

        Assert.Equal("b.bin", Assert.Single(extraction.Files).RelativePath);
        using var result = File.OpenRead(Assert.Single(Directory.GetFiles(output.Destination)));
        Assert.Equal(SolidAesContinuationHash, Sha256(result));
    }

    [Fact]
    public void RejectsAnInvalidInterimCiphertextChecksumBeforePublishingTheSelection() {
        string[] paths = EncryptedVolumePaths("data-crc-split", 4);
        paths[1] = EncryptedVolumePath("control-declared-intermediate-crc", 2);
        using var output = new ArchiveFixtures();
        var options = new ArchiveExtractionOptions { Rar5Password = SolidAesPassword };

        var error = Assert.Throws<InvalidDataException>(() =>
            ArchiveExtractor.ExtractRar5Volumes(paths, output.Destination, options));

        Assert.Contains("volume 2", error.Message, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("split part failed verification", error.Message, StringComparison.Ordinal);
        Assert.False(Directory.Exists(output.Destination));
        Assert.Empty(Directory.GetDirectories(output.Root, ".officeimo-archive-*"));
    }

    [Fact]
    public void ValidInterimCiphertextChecksumDoesNotPublishCorruptPlaintext() {
        string[] paths = EncryptedVolumePaths("data-crc-split", 4);
        paths[0] = EncryptedVolumePath("control-damaged-ciphertext-valid-part-crc", 1);
        using var inspection = ArchiveInspector.OpenRar5Volumes(paths, new ArchiveInspectionOptions { Rar5Password = SolidAesPassword });
        using var output = new MemoryStream();
        output.WriteByte(42);

        var error = Assert.Throws<InvalidDataException>(() => inspection.CopyTo(0, output));

        Assert.Contains("a.bin", error.Message, StringComparison.Ordinal);
        Assert.DoesNotContain("split part failed verification", error.Message, StringComparison.Ordinal);
        Assert.Equal(new byte[] { 42 }, output.ToArray());
    }

    [Theory]
    [InlineData("data-crc-split", "control-disagreeing-continuation-iv", "split member headers disagree")]
    [InlineData("headers-crc-split", "control-damaged-encrypted-successor-main-iv", "RAR5 header")]
    public void InvalidSuccessorMetadataPreventsEncryptedVolumeInventory(string archive, string control, string diagnostic) {
        string[] paths = EncryptedVolumePaths(archive, 4);
        paths[1] = EncryptedVolumePath(control, 2);

        var error = Assert.Throws<InvalidDataException>(() =>
            ArchiveInspector.OpenRar5Volumes(paths, new ArchiveInspectionOptions { Rar5Password = SolidAesPassword }));

        Assert.Contains("volume 2", error.Message, StringComparison.OrdinalIgnoreCase);
        Assert.Contains(diagnostic, error.Message, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void EncryptedVolumeSetsRequireACompleteOrderedSequence() {
        string[] paths = EncryptedVolumePaths("headers-crc-split", 4);
        var options = new ArchiveInspectionOptions { Rar5Password = SolidAesPassword };

        var missing = Assert.Throws<InvalidDataException>(() => ArchiveInspector.OpenRar5Volumes(
            new[] { paths[0], paths[2], paths[3] }, options));
        var inverted = Assert.Throws<InvalidDataException>(() => ArchiveInspector.OpenRar5Volumes(
            new[] { paths[1], paths[0], paths[2], paths[3] }, options));

        Assert.Contains("volume number", missing.Message, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("volume number", inverted.Message, StringComparison.OrdinalIgnoreCase);
    }

    private static string[] EncryptedVolumePaths(string archive, int count) =>
        Enumerable.Range(1, count).Select(number => EncryptedVolumePath(archive, number)).ToArray();

    private static string EncryptedVolumePath(string archive, int number) =>
        Path.Combine(AppContext.BaseDirectory, "Fixtures", "IndependentRar5Encryption", FormattableString.Invariant($"{archive}.part{number}.rar"));
}
