using System.Security.Cryptography;

namespace OfficeIMO.Archives.Tests;

public sealed class BZip2ArchiveTests {
    [Theory]
    [InlineData("reference-empty.bz2", 0, "e3b0c44298fc1c149afbf4c8996fb92427ae41e4649b934ca495991b7852b855")]
    [InlineData("reference-level9.bz2", 3020, "3f1b4ac92166141faeb416f2506b81dacd8f093e721a5ec83aaad9dea89520fe")]
    [InlineData("mixed-level-concat.bz2", 6040, "fb7cbb337ee2504c7c9195733287f2b8b666d35ed63ffca43019313a59c1722b")]
    [InlineData("nonzero-padding-concat.bz2", 3026, "ffd5633ed478b0ec0fd223f6d8aa84e76f8b8dbbb9b6abf8869e392b8e2b538e")]
    [InlineData("hand-multiblock.bz2", 86, "0723f54996483ac22f1e6244c5521af6d25aeeaa6b329f6a622b19791becb053")]
    [InlineData("huff-incomplete.bz2", 1, "559aead08264d5795d3909718cdd05abd49572e84fe55590eef31a88a08fdffd")]
    [InlineData("huff-width20.bz2", 19, "5f9a753613d87b8a17302373c4aee56faa310d3b24b6ae1862d673aa22e1790f")]
    [InlineData("selector-extra-32767.bz2", 6, "b493d48364afe44d11c0165cf470a4164d1e2609911ef998be868d46ade3de4e")]
    [InlineData("zle-over-selector-change.bz2", 160, "521375f52e35335b74c83a87f8ec3dd87687b887324d63c62529274fe4326760")]
    [InlineData("selector-six-trees.bz2", 256, "40aff2e9d2d8922e47afd4648e6967497158785fbd1da870e7110266bf944880")]
    [InlineData("symmap-empty-group.bz2", 1, "559aead08264d5795d3909718cdd05abd49572e84fe55590eef31a88a08fdffd")]
    [InlineData("rle1-max-bzh1.bz2", 5180000, "a814def8b164daa772195892e48d8bd4cf284f663a35b083a07c2e94adce05fa")]
    public void IndependentStreamsDecodeExactlyFromShortReads(string file, int length, string sha256) {
        using var source = new ShortReadStream(File.ReadAllBytes(Fixture(file)));
        using var destination = new MemoryStream();
        Assert.Equal(length, BZip2Archive.Decompress(source, destination));
        destination.Position = 0;
        using var hash = SHA256.Create();
        Assert.Equal(sha256, BitConverter.ToString(hash.ComputeHash(destination)).Replace("-", string.Empty).ToLowerInvariant());
        Assert.True(source.CanRead);
        Assert.True(destination.CanWrite);
    }

    [Theory]
    [InlineData("bad-block-crc.bz2")]
    [InlineData("bad-combined-crc.bz2")]
    [InlineData("bad-origptr.bz2")]
    [InlineData("truncated-tail.bz2")]
    [InlineData("trailing-zero-byte.bz2")]
    [InlineData("bwt-cap-first-overflow.bz2")]
    [InlineData("huff-width21.bz2")]
    [InlineData("rle1-missing-count.bz2")]
    [InlineData("selector-invalid-extra.bz2")]
    public void MalformedStreamsReportCompressedOffsets(string file) {
        using var source = File.OpenRead(Fixture(file));
        OfficeInvalidFileException failure = Assert.Throws<OfficeInvalidFileException>(() => BZip2Archive.Decompress(source, Stream.Null));
        Assert.InRange(failure.Offset ?? -1, 0, source.Length);
    }

    [Fact]
    public void ValidLegacyRandomizationReportsAnUnsupportedProfile() {
        using var source = File.OpenRead(Fixture("legacy-randomized.bz2"));
        Assert.Throws<NotSupportedException>(() => BZip2Archive.Decompress(source, Stream.Null));
    }

    [Theory]
    [InlineData("legacy-randomized-bzip2.zip")]
    [InlineData("legacy-randomized-bzip2.7z")]
    public void LegacyRandomizationIsReportedAsAnUnsupportedMember(string file) {
        using var archive = ArchiveReader.Open(Fixture(file));
        ArchiveMemberVerification result = Assert.Single(archive.Verify().Members);
        Assert.Equal(ArchiveVerificationStatus.Unsupported, result.Status);
        Assert.Equal("BZIP2_RANDOMIZED", result.Code);
        Assert.Throws<NotSupportedException>(() => archive.OpenRead(0));
    }

    [Fact]
    public void BlockCapacityExpansionAndWorkRespectSeparateLimits() {
        using var source = File.OpenRead(Fixture("rle1-max-bzh1.bz2"));
        var limits = new ArchiveDecompressionOptions { MaxWindowBytes = 99999 };
        Assert.Equal(nameof(limits.MaxWindowBytes), Assert.Throws<OfficeLimitExceededException>(
            () => BZip2Archive.Decompress(source, Stream.Null, limits)).LimitName);
        source.Position = 0;
        limits = new ArchiveDecompressionOptions { MaxExpandedBytes = 5179999 };
        Assert.Equal(nameof(limits.MaxExpandedBytes), Assert.Throws<OfficeLimitExceededException>(
            () => BZip2Archive.Decompress(source, Stream.Null, limits)).LimitName);
        source.Position = 0;
        limits = new ArchiveDecompressionOptions { MaxDecompressionWorkBytes = 20 };
        Assert.Equal(nameof(limits.MaxDecompressionWorkBytes), Assert.Throws<OfficeLimitExceededException>(
            () => BZip2Archive.Decompress(source, Stream.Null, limits)).LimitName);
    }

    [Theory]
    [InlineData("reference-payload.bz2", nameof(ArchiveFormat.BZip2), "reference-payload")]
    [InlineData("gnu-reference.tar.bz2", nameof(ArchiveFormat.TarBZip2), "payload.bin")]
    [InlineData("concat-inside-tar.tar.bz2", nameof(ArchiveFormat.TarBZip2), "payload.bin")]
    [InlineData("reference-bzip2.zip", nameof(ArchiveFormat.Zip), "payload.bin")]
    [InlineData("python-bzip2-descriptor.zip", nameof(ArchiveFormat.Zip), "payload.bin")]
    [InlineData("python-bzip2-zip64-descriptor.zip", nameof(ArchiveFormat.Zip), "payload.bin")]
    [InlineData("reference-bzip2.7z", nameof(ArchiveFormat.SevenZip), "payload.bin")]
    [InlineData("crc-free-bzip2.7z", nameof(ArchiveFormat.SevenZip), "payload.bin")]
    public void ArchiveRoutesVerifyAndPublishNativeProducerPayloads(string file, string formatName, string name) {
        ArchiveFormat format = ArchiveTestFormats.Named(formatName);
        string path = Fixture(file);
        byte[] expected = File.ReadAllBytes(Fixture("payload.bin"));
        using var output = new ArchiveFixtures();
        using var archive = ArchiveReader.Open(path);
        Assert.Equal(format, archive.Format);
        ArchiveEntry entry = Assert.Single(archive.Entries);
        Assert.Equal(name, entry.RawName);
        if (format == ArchiveFormat.Zip || format == ArchiveFormat.SevenZip) Assert.Equal(ArchiveCompression.BZip2, entry.Compression);
        ArchiveMemberVerification verification = Assert.Single(archive.Verify().Members);
        Assert.Equal(ArchiveVerificationStatus.Verified, verification.Status);
        Assert.True(verification.IntegrityChecks.HasFlag(ArchiveIntegrityChecks.Checksum));
        using var copy = new MemoryStream();
        archive.CopyTo(entry.Ordinal, copy);
        Assert.Equal(expected, copy.ToArray());
        Assert.Equal(format, ArchiveReader.Extract(path, output.Destination).Format);
        Assert.Equal(expected, File.ReadAllBytes(Path.Combine(output.Destination, name)));
    }

    [Fact]
    public void IndependentSolidFolderSharesDecodedWorkInRequestedOrder() {
        using var archive = ArchiveReader.Open(Fixture("reference-solid-bzip2.7z"));
        int second = archive.Entries.Single(entry => entry.RawName == "second.bin").Ordinal;
        int first = archive.Entries.Single(entry => entry.RawName == "payload.bin").Ordinal;
        int[] ordinals = { second, first };
        ArchiveReadPlan plan = archive.PlanRead(ordinals);
        Assert.Equal(1, plan.SevenZipFolderCount);
        Assert.Equal(3250, plan.DecodedBytes);
        using ArchiveReadBatch result = archive.ReadMembers(ordinals, plan.SelectedBytes);
        Assert.Equal(ordinals, result.Members.Select(member => member.Entry.Ordinal));
        Assert.Equal(File.ReadAllBytes(Fixture("second.bin")), Read(result.Members[0].Content));
        Assert.Equal(File.ReadAllBytes(Fixture("payload.bin")), Read(result.Members[1].Content));
    }

    [Fact]
    public void FilteredBZip2FolderReportsTheUnsupportedCoderChain() {
        Assert.Throws<NotSupportedException>(() => ArchiveReader.Open(Fixture("reference-delta-bzip2.7z")));
    }

    [Theory]
    [InlineData("bad-footer.tar.bz2")]
    [InlineData("valid-second-empty.zip")]
    [InlineData("truncated-first.7z")]
    public void LateEnvelopeErrorsNeverPublishAnExtractionDirectory(string file) {
        using var output = new ArchiveFixtures();
        Assert.Throws<OfficeInvalidFileException>(() => ArchiveReader.Extract(Fixture(file), output.Destination));
        Assert.False(Directory.Exists(output.Destination));
    }

    [Theory]
    [InlineData(ArchiveCompressionLevel.Fastest, '1')]
    [InlineData(ArchiveCompressionLevel.Fast, '3')]
    [InlineData(ArchiveCompressionLevel.Default, '9')]
    [InlineData(ArchiveCompressionLevel.Best, '9')]
    [InlineData(ArchiveCompressionLevel.Smallest, '9')]
    public void WriterLevelRoundTripsRegardlessOfFlushAndChunking(ArchiveCompressionLevel level, char blockDigit) {
        byte[] plain = File.ReadAllBytes(Fixture("profile-input.bin"));
        using var one = new MemoryStream();
        using var many = new MemoryStream();
        using (var source = new MemoryStream(plain, writable: false)) BZip2Archive.Compress(source, one, level, default);
        using (Stream writer = BZip2Archive.CreateWriter(many, level, leaveOpen: true)) {
            for (int position = 0; position < plain.Length;) {
                int count = Math.Min(4093, plain.Length - position);
                writer.Write(plain, position, count);
                writer.Flush();
                position += count;
            }
        }
        byte[] expected = one.ToArray();
        Assert.Equal((byte)blockDigit, expected[3]);
        Assert.Equal(expected, many.ToArray());
        using var decoded = new MemoryStream();
        BZip2Archive.Decompress(new MemoryStream(expected), decoded);
        Assert.Equal(plain, decoded.ToArray());
        Assert.True(many.CanWrite);
#if NET8_0_OR_GREATER
        using var span = new MemoryStream();
        using (Stream writer = BZip2Archive.CreateWriter(span, level, leaveOpen: true)) writer.Write(plain.AsSpan());
        Assert.Equal(expected, span.ToArray());
#endif
    }

    [Fact]
    public void AMemberAfterALargerOneKeepsToItsOwnBlockSize() {
        // A few bytes too many, without a run among the last ones: only the check of single literals can refuse them.
        var content = new byte[100_030];
        new Random(1).NextBytes(content);
        using var compressed = new MemoryStream();
        BZip2Archive.Compress(new MemoryStream(content), compressed, ArchiveCompressionLevel.Best, default);
        byte[] large = compressed.ToArray();
        byte[] mislabelled = (byte[])large.Clone();
        Assert.Equal((byte)'9', large[3]);
        mislabelled[3] = (byte)'1';

        Assert.Equal(2 * content.Length, BZip2Archive.Decompress(new MemoryStream(large.Concat(large).ToArray()), Stream.Null));
        Assert.Throws<OfficeInvalidFileException>(() => BZip2Archive.Decompress(new MemoryStream(large.Concat(mislabelled).Concat(large).ToArray()), Stream.Null));
    }

    [Fact]
    public void RleExpansionAcrossTheConfiguredBlockBoundaryPreservesEveryByte() {
        var input = new byte[910_000];
        for (int i = 0; i < input.Length; i++) input[i] = (byte)((i / 4) % 251);
        using var encoded = new MemoryStream();
        BZip2Archive.Compress(new MemoryStream(input, writable: false), encoded);
        encoded.Position = 0;
        using var decoded = new MemoryStream();
        BZip2Archive.Decompress(encoded, decoded);
        Assert.Equal(input, decoded.ToArray());
    }

    [Fact]
    public void TarWriterEmitsAVerifiedBZip2WrappedTar() {
        byte[] payload = File.ReadAllBytes(Fixture("payload.bin"));
        using var output = new ArchiveFixtures();
        string path = Path.Combine(output.Root, "payload.tar.bz2");
        TestArchives.Write(ArchiveFormat.TarBZip2, path, new[] { ArchiveWriteEntry.File("payload.bin", payload) });
        Assert.Equal(ArchiveFormat.TarBZip2, ArchiveReader.Extract(path, output.Destination).Format);
        Assert.Equal(payload, File.ReadAllBytes(Path.Combine(output.Destination, "payload.bin")));
    }

    private static string Fixture(string file) => Path.Combine(AppContext.BaseDirectory, "Fixtures", "IndependentBZip2", file);

    private static byte[] Read(Stream source) {
        using var output = new MemoryStream();
        source.CopyTo(output);
        return output.ToArray();
    }

    private sealed class ShortReadStream(byte[] content) : MemoryStream(content) {
        public override bool CanSeek => false;
        public override int Read(byte[] buffer, int offset, int count) => base.Read(buffer, offset, Math.Min(count, 7));
    }
}
