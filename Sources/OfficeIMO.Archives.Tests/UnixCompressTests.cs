using System.Security.Cryptography;
using OfficeIMO.Reader;
using OfficeIMO.Reader.Archives;

namespace OfficeIMO.Archives.Tests;

public sealed class UnixCompressTests {
    [Theory]
    [InlineData("native-empty.Z", 0, "e3b0c44298fc1c149afbf4c8996fb92427ae41e4649b934ca495991b7852b855")]
    [InlineData("native-byte.Z", 1, "559aead08264d5795d3909718cdd05abd49572e84fe55590eef31a88a08fdffd")]
    [InlineData("native-width9-at-fill.Z", 256, "ae8d8d718868107c79c4e4058b6162526a93fb43029d967fea33abc28ab24c63")]
    [InlineData("native-width16.Z", 135168, "956067feb0215cbad8c7bdb28f4b92fc908044bb08c170e79345e060c9c27f97")]
    [InlineData("native-width10-clear.Z", 120000, "035f082adc25df32ae567da208a4528277be7a2b01bc9c52502bbca8fa6ca13b")]
    [InlineData("hand-non-block-grow16.Z", 32521, "7f48c32eb3de694b3e61ae018e8a8bcfb154e32d67fda9b27f64e354162e0556")]
    [InlineData("hand-non-block-grow10-padding-ones.Z", 265, "ee0edc03246076ebb5523490c9fbeb35bf076879042d385c490a9af2ceff0012")]
    [InlineData("hand-block-equal-next.Z", 3, "cb1ad2119d8fafb69566510ee712661f9f14b83385006ef92aec47f523a38358")]
    [InlineData("hand-non-block-equal-next.Z", 3, "cb1ad2119d8fafb69566510ee712661f9f14b83385006ef92aec47f523a38358")]
    [InlineData("hand-consecutive-clear.Z", 2, "58bb119c35513a451d24dc20ef0e9031ec85b35bfc919d263e7e5d9868909cb5")]
    [InlineData("hand-early-clear-padding-ones.Z", 6, "4061d0e965007a7c4d6dfa823957a0e0c88a59c573827654b9834285899dc98b")]
    [InlineData("hand-final-padding-ones.Z", 1, "559aead08264d5795d3909718cdd05abd49572e84fe55590eef31a88a08fdffd")]
    [InlineData("hand-non-block-eof-at-saturation.Z", 257, "6cc117b0a411bdb4c8df141db0ebe7b3596a0d349982de481b64ac91fbf6907a")]
    [InlineData("hand-truncation-indistinguishable.Z", 2, "38164fbd17603d73f696b8b4d72664d735bb6a7c88577687fd2ae33fd6964153")]
    public void ReconstructsExactNativeAndAuthoredByteStreams(string fixture, int length, string digest) {
        using var source = File.OpenRead(Fixture(fixture));
        using var output = new MemoryStream();

        Assert.Equal(length, UnixCompressArchive.Decompress(source, output));

        Assert.Equal(length, output.Length);
        Assert.Equal(digest, Sha(output.ToArray()));
        Assert.Equal(source.Length, source.Position);
    }

    [Fact]
    public void AcceptsEofAfterCompleteWidthGrowthPadding() {
        byte[] bytes = File.ReadAllBytes(Fixture("hand-non-block-grow10-padding-ones.Z"));
        using var source = new MemoryStream(bytes, 0, 300, writable: false);
        using var output = new MemoryStream();

        Assert.Equal(257, UnixCompressArchive.Decompress(source, output));
        Assert.Equal("6cc117b0a411bdb4c8df141db0ebe7b3596a0d349982de481b64ac91fbf6907a", Sha(output.ToArray()));
        Assert.Equal(source.Length, source.Position);
    }

    [Theory]
    [InlineData("hand-block-bad-first.Z")]
    [InlineData("hand-block-bad-later.Z")]
    [InlineData("hand-initial-clear.Z")]
    [InlineData("hand-post-clear-nonliteral.Z")]
    [InlineData("hand-terminal-clear-truncated-padding.Z")]
    [InlineData("hand-partial-first-code.Z")]
    [InlineData("hand-two-byte-header.Z")]
    public void RejectsStructurallyInvalidStreams(string fixture) {
        using var source = File.OpenRead(Fixture(fixture));
        Assert.Throws<OfficeInvalidFileException>(() => UnixCompressArchive.Decompress(source, Stream.Null));
    }

    [Theory]
    [InlineData("native-width9-ambiguous.Z")]
    [InlineData("hand-header-width-08.Z")]
    [InlineData("hand-header-width-17.Z")]
    [InlineData("hand-reserved-20.Z")]
    public void DeclinesUnqualifiedOrAmbiguousStreams(string fixture) {
        using var source = File.OpenRead(Fixture(fixture));
        Assert.Throws<NotSupportedException>(() => UnixCompressArchive.Decompress(source, Stream.Null));
    }

    [Fact]
    public void InspectsAndExtractsTheNativeTarWrapper() {
        string path = Fixture("native-ustar.tar.Z");
        using var inspection = ArchiveReader.Open(path);
        Assert.Equal(ArchiveFormat.TarUnixCompress, inspection.Format);
        Assert.Equal(new[] { "intro.txt", "nested/page.dat" }, inspection.Entries.Select(entry => entry.RawName));
        var selected = inspection.Entries[1];
        using var output = new MemoryStream();
        inspection.CopyTo(selected.Ordinal, output);
        const string pageDigest = "a8abae48d452d48bf842d9b7c6f6507c4d6dfa329e1dedb8ab64b00b5371cc4b";
        Assert.Equal(pageDigest, Sha(output.ToArray()));
        Assert.All(inspection.Verify().Members, member => {
            Assert.Equal(ArchiveVerificationStatus.Verified, member.Status);
            Assert.Equal(ArchiveIntegrityChecks.Structure, member.IntegrityChecks);
        });

        using var destination = new ArchiveFixtures();
        var result = ArchiveReader.Extract(path, destination.Destination);
        Assert.Equal(ArchiveFormat.TarUnixCompress, result.Format);
        Assert.Equal(2, result.Files.Count);
        Assert.Equal(pageDigest, Sha(File.ReadAllBytes(Path.Combine(destination.Destination, "nested", "page.dat"))));
    }

    [Fact]
    public void NativeTarWrapperReachesTheDocumentReaderByPath() {
        string path = Fixture("native-ustar.tar.Z");
        var reader = new OfficeDocumentReaderBuilder().AddPlainTextHandlers().AddArchiveHandler().Build();

        var chunk = Assert.Single(reader.Enumerate(path, new() { ComputeHashes = false }), item => item.Warnings == null);

        Assert.EndsWith("native-ustar.tar.Z::intro.txt", chunk.Location.Path, StringComparison.Ordinal);
        Assert.Equal("Unix compress TAR fixture\n", chunk.Text);
    }

    [Fact]
    public void StandaloneInspectionUsesTheSourceNameAndReportsStructureOnly() {
        const string name = "native-byte.Z";
        using var inspection = ArchiveReader.Open(Fixture(name));
        Assert.Equal(ArchiveFormat.UnixCompress, inspection.Format);
        var member = Assert.Single(inspection.Entries);
        Assert.Equal("native-byte", member.RawName);
        using var destination = new MemoryStream();
        inspection.CopyTo(member.Ordinal, destination);
        Assert.Equal(new byte[] { (byte)'A' }, destination.ToArray());
        Assert.Equal(ArchiveIntegrityChecks.Structure, Assert.Single(inspection.Verify().Members).IntegrityChecks);
    }

    [Fact]
    public void ChecksWorkspaceAndWorkBeforePublishingBytes() {
        using var source = File.OpenRead(Fixture("native-byte.Z"));
        using var output = new MemoryStream();

        var window = Assert.Throws<OfficeLimitExceededException>(() =>
            UnixCompressArchive.Decompress(source, output, new ArchiveDecompressionOptions { MaxWindowBytes = 524287 }));
        Assert.Equal(nameof(ArchiveDecompressionOptions.MaxWindowBytes), window.LimitName);
        Assert.Equal(524287L, window.Limit);
        source.Position = 0;
        var work = Assert.Throws<OfficeLimitExceededException>(() =>
            UnixCompressArchive.Decompress(source, output, new ArchiveDecompressionOptions { MaxDecompressionWorkBytes = 3 }));
        Assert.Equal(nameof(ArchiveDecompressionOptions.MaxDecompressionWorkBytes), work.LimitName);
        Assert.Equal(0, output.Length);
        source.Position = 0;
        Assert.Equal(1, UnixCompressArchive.Decompress(source, output, new ArchiveDecompressionOptions { MaxWindowBytes = 524288 }));
        Assert.Equal(new byte[] { (byte)'A' }, output.ToArray());
    }

    [Fact]
    public void RejectsEofBeforeTheAdmittedInputBoundary() {
        using var source = new ShrinkAfterHeaderStream(File.ReadAllBytes(Fixture("native-byte.Z")));
        using var output = new MemoryStream();

        var failure = Assert.Throws<OfficeInvalidFileException>(() => UnixCompressArchive.Decompress(source, output));

        Assert.Contains("admitted", failure.Message);
        Assert.Equal(0, output.Length);
    }

    [Theory]
    [InlineData(1)]
    [InlineData(2)]
    [InlineData(3)]
    public void ReportsCancellationDuringAnInvalidHeaderRead(int readNumber) {
        byte[] header = { 0x1f, 0x9d, 0x90 };
        header[readNumber - 1] = 0;
        using var cancellation = new CancellationTokenSource();
        using var source = new CancelOnHeaderReadStream(header, readNumber, cancellation);

        Assert.Throws<OperationCanceledException>(() =>
            UnixCompressArchive.Decompress(source, Stream.Null, cancellationToken: cancellation.Token));
    }

    private sealed class ShrinkAfterHeaderStream(byte[] bytes) : MemoryStream(bytes) {
        public override int Read(byte[] buffer, int offset, int count) {
            int read = base.Read(buffer, offset, count);
            if (Position == 3 && Length > 3) SetLength(3);
            return read;
        }
    }

    private sealed class CancelOnHeaderReadStream(byte[] bytes, int readNumber, CancellationTokenSource cancellation) : MemoryStream(bytes) {
        public override int Read(byte[] buffer, int offset, int count) {
            int read = base.Read(buffer, offset, count);
            if (Position == readNumber) cancellation.Cancel();
            return read;
        }
    }

    private static string Fixture(string name) =>
        Path.Combine(AppContext.BaseDirectory, "Fixtures", "IndependentUnixCompress", name);

    private static string Sha(byte[] bytes) {
        using SHA256 sha = SHA256.Create();
        return BitConverter.ToString(sha.ComputeHash(bytes)).Replace("-", "").ToLowerInvariant();
    }
}
