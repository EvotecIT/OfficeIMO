namespace OfficeIMO.Archives.Tests;

public sealed partial class Rar5ArchiveTests {
    [Theory]
    [InlineData("cmt-only-ascii", 6, "Small inert encrypted RAR5 archive comment.\n")]
    [InlineData("cmt-only-aligned-unicode", 6, "Odczyt: żółć, 鍵, 🐋.....")]
    [InlineData("cmt-and-qo-unicode", 6, "Odczyt: żółć, 鍵, 🐋.")]
    [InlineData("qo-only-8192", 6, null)]
    [InlineData("qo-only-8193", 6, null)]
    [InlineData("qo-only-12289", 4, null)]
    public void ReadsEncryptedServiceVolumesUsingPrimaryHeadersAndVerifiedComments(string fixture, int volumeCount, string? comment) {
        string[] paths = EncryptedVolumePaths("service-" + fixture, volumeCount);
        var options = new ArchiveReadOptions { Rar5Password = SolidAesPassword };
        Stream[] volumes = paths.Select(path => (Stream)new MemoryStream(File.ReadAllBytes(path), writable: false)).ToArray();
        Rar5ArchiveInfo archive;
        try {
            archive = ArchiveReader.InspectRar5Volumes(volumes, options);
        } finally {
            foreach (Stream volume in volumes) volume.Dispose();
        }

        Assert.Equal(volumeCount, archive.VolumeCount);
        Assert.Equal(new[] { "a.bin", "b.bin", "c.bin" }, archive.Entries.Select(entry => entry.Name));
        Assert.Equal(comment, archive.Comment);
        Assert.Equal(comment == null ? null : (int?)0, archive.CommentCompressionMethod);
        AssertEncryptedServiceContinuation(paths);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ReadsSelectedContinuationWithOpaqueCacheMutationOrExactEnd(bool allCacheBodiesChanged) {
        string[] paths = allCacheBodiesChanged
            ? EncryptedVolumePaths("service-control-every-qo-payload-damaged", 6)
            : EncryptedVolumePaths("service-qo-only-8192", 6);
        if (!allCacheBodiesChanged) paths[0] = EncryptedVolumePath("service-control-qo-tail-removed", 1);

        AssertEncryptedServiceContinuation(paths);
    }

    [Theory]
    [InlineData("qo-only-8192", "qo-tail-17-zero", 1)]
    [InlineData("qo-only-8192", "qo-tail-18-nonzero", 1)]
    [InlineData("qo-only-8192", "qo-tail-19-zero", 1)]
    [InlineData("qo-only-8192", "final-tail-18-zero", 6)]
    [InlineData("cmt-only-ascii", "no-qo-tail-18-zero", 1)]
    public void RejectsUnqualifiedEncryptedServiceVolumeTails(string fixture, string control, int changedPart) {
        string[] paths = EncryptedVolumePaths("service-" + fixture, 6);
        paths[changedPart - 1] = EncryptedVolumePath("service-control-" + control, changedPart);

        var error = Assert.Throws<Rar5EncryptionNotSupportedException>(() =>
            ArchiveInspector.OpenRar5Volumes(paths, new ArchiveInspectionOptions { Rar5Password = SolidAesPassword }));

        Assert.Contains(FormattableString.Invariant($"volume {changedPart}"), error.Message, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("trailing bytes", error.Message, StringComparison.OrdinalIgnoreCase);
    }

    [Theory]
    [InlineData("nonfinal-end-bad-crc", "checksum")]
    [InlineData("nonfinal-end-truncated", "truncated")]
    public void RequiresACompleteVerifiedEndForANonfinalEncryptedServiceVolume(string control, string diagnostic) {
        string[] paths = EncryptedVolumePaths("service-qo-only-8192", 6);
        paths[0] = EncryptedVolumePath("service-control-" + control, 1);

        var error = Assert.Throws<InvalidDataException>(() =>
            ArchiveInspector.OpenRar5Volumes(paths, new ArchiveInspectionOptions { Rar5Password = SolidAesPassword }));

        Assert.Contains("volume 1", error.Message, StringComparison.OrdinalIgnoreCase);
        Assert.Contains(diagnostic, error.Message, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void InvalidEncryptedCommentPreventsExtractingAnOtherwiseIntactSelection() {
        string[] paths = EncryptedVolumePaths("service-cmt-only-ascii", 6);
        paths[0] = EncryptedVolumePath("service-control-comment-payload-damaged", 1);
        using var output = new ArchiveFixtures();
        var options = new ArchiveExtractionOptions { Rar5Password = SolidAesPassword, IncludeFile = path => path == "c.bin" };

        var error = Assert.Throws<InvalidDataException>(() => ArchiveExtractor.ExtractRar5Volumes(paths, output.Destination, options));

        Assert.Contains("archive comment", error.Message, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("checksum", error.Message, StringComparison.OrdinalIgnoreCase);
        Assert.False(Directory.Exists(output.Destination));
        Assert.Empty(Directory.GetDirectories(output.Root, ".officeimo-archive-*"));
    }

    [Theory]
    [InlineData("cmt", "cmt-only-ascii")]
    [InlineData("qo", "qo-only-8192")]
    public void RejectsCrcIntegrityInEncryptedSolidSetsWithServices(string service, string fixture) {
        string[] paths = EncryptedVolumePaths("service-" + fixture, 6);
        paths[0] = EncryptedVolumePath("service-control-crc-" + service, 1);

        var error = Assert.Throws<Rar5EncryptionNotSupportedException>(() =>
            ArchiveInspector.OpenRar5Volumes(paths, new ArchiveInspectionOptions { Rar5Password = SolidAesPassword }));

        Assert.Contains("volume 1", error.Message, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("BLAKE2sp integrity", error.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void RejectsACheckedQuickOpenLocatorThatDisagreesWithThePrimaryHeader() {
        string[] paths = EncryptedVolumePaths("service-qo-only-8192", 6);
        paths[0] = EncryptedVolumePath("service-control-qo-locator-mismatch", 1);

        var error = Assert.Throws<Rar5EncryptionNotSupportedException>(() =>
            ArchiveInspector.OpenRar5Volumes(paths, new ArchiveInspectionOptions { Rar5Password = SolidAesPassword }));

        Assert.Contains("volume 1", error.Message, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("locator does not match the primary header", error.Message, StringComparison.OrdinalIgnoreCase);
    }

    private static void AssertEncryptedServiceContinuation(string[] paths) {
        using var inspection = ArchiveInspector.OpenRar5Volumes(paths, new ArchiveInspectionOptions { Rar5Password = SolidAesPassword });
        using ArchiveReadBatch result = inspection.ReadMembersToTemporaryStorage(new[] { 1, 2 }, 61_653);
        Assert.Collection(result.Members,
            member => {
                Assert.Equal("b.bin", member.Entry.RawName);
                Assert.Equal(SolidAesContinuationHash, Sha256(member.Content));
            },
            member => {
                Assert.Equal("c.bin", member.Entry.RawName);
                Assert.Equal(SolidAesResetHash, Sha256(member.Content));
            });
    }
}
