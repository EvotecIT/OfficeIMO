using System.Globalization;
using System.Security.Cryptography;
using OfficeIMO.Compression;
using OfficeIMO.Reader;
using OfficeIMO.Reader.Archives;

namespace OfficeIMO.Archives.Tests;

public sealed class BrotliArchiveTests {
    public static IEnumerable<object[]> CliStreams() {
        int[] qualities = { 2, 3, 4, 5, 6, 7, 8, 9, 0, 1, 10, 11, 6, 7, 8 };
        for (int i = 0; i < qualities.Length; i++) {
            int window = i + 10;
            yield return new object[] {
                $"q{qualities[i]}-w{window}.br", window, 584120,
                "3EF9CDB77E454228186B326BA091596C0AB4831927C3397B28DCD2FA603171F8"
            };
        }
        yield return new object[] { "dictionary.br", 22, 20, "108D75196E7DE3EA52D8695E3F26BB3AF054B7C71C7776C82DB14811FCB23715" };
        yield return new object[] { "metadata.br", 22, 19, "D7BFE0EA50821BA6BF2AD343BD22AF2533351D7EFBD389AC4594203EE7082268" };
        yield return new object[] { "uncompressed.br", 16, 2048, "1B1EB41F62DB5CD134F93F97A8177508AA047B0E4E17AC297090244075D53607" };
        yield return new object[] { "empty.br", 22, 0, "E3B0C44298FC1C149AFBF4C8996FB92427AE41E4649B934CA495991B7852B855" };
    }

    [Theory]
    [MemberData(nameof(CliStreams))]
    public void IncrementalDecoderMatchesIndependentCliWithShortReads(string name, int windowBits, int size, string hash) {
        DecodeInReadsOf(317, name, windowBits, size, hash);
        // One read here spans several meta-blocks.
        DecodeInReadsOf(400_000, name, windowBits, size, hash);
    }

    private static void DecodeInReadsOf(int length, string name, int windowBits, int size, string hash) {
        using var source = new ShortReads(Fixture(name));
        using var reader = new ManagedBrotliReadStream(source, size, (1 << windowBits) - 16, leaveOpen: true);
        using var output = new MemoryStream();
        var buffer = new byte[length];
        int read;
        while ((read = reader.Read(buffer, 1, buffer.Length - 1)) != 0) output.Write(buffer, 1, read);
        Assert.Equal(size, output.Length);
        Assert.Equal(hash, Hash(output.ToArray()));
        Assert.Equal(0, reader.Read(buffer, 0, buffer.Length));
    }

    [Fact]
    public void DirectAndPostfixDistancesDecodeInTheSameMetaBlock() {
        // RFC 7932 vector checked with brotli -d. It inserts 20 bytes, copies 8 from
        // distance 8 using a direct code, and copies 12 from distance 20 with two postfix bits.
        byte[] wire = { 0xE2, 0x04, 0x00, 0x12, 0x54, 0x90, 0x50, 0x05, 0x63, 0x51, 0x5D, 0x8C, 0x94, 0x30, 0xDF, 0x20 };
        using var source = new MemoryStream(wire);
        using var output = new MemoryStream();
        Assert.Equal(40, BrotliArchive.Decompress(source, output));
        Assert.Equal("ABAAAABBAABBBBBABBAABBBABBAAAABBBBBABBAA", Encoding.ASCII.GetString(output.ToArray()));
    }

    [Theory]
    [InlineData("220020C20000001114900400")] // two consecutive literal blocks of the same type
    [InlineData("220000002110412114900400")] // a declared literal prefix tree the context map never uses
    public void ValidStreamsThatReferenceBlockTypesAndTreesLooselyDecode(string hex) {
        byte[] bytes = Enumerable.Range(0, hex.Length / 2)
            .Select(i => byte.Parse(hex.Substring(i * 2, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture)).ToArray();
        using var output = new MemoryStream();
        BrotliArchive.Decompress(new MemoryStream(bytes), output);
        Assert.Equal("AA", System.Text.Encoding.ASCII.GetString(output.ToArray()));
    }

    [Theory]
    [InlineData("", 0, "more compressed input")]
    [InlineData("86", 0, "zero alignment bits")]
    [InlineData("0600", 1, "end of stream")]
    [InlineData("1C", 0, "a zero metadata reserved bit")]
    [InlineData("040000", 2, "a minimal meta-block length")]
    [InlineData("02000000545010", 5, "a distinct prefix symbol inside its alphabet")]
    public void FormatErrorsIdentifyTheInputByte(string hex, long offset, string expected) {
        byte[] bytes = Enumerable.Range(0, hex.Length / 2)
            .Select(i => byte.Parse(hex.Substring(i * 2, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture)).ToArray();
        using var source = new MemoryStream();
        source.WriteByte(0xff);
        source.Write(bytes, 0, bytes.Length);
        source.Position = 1;
        var error = Assert.Throws<OfficeInvalidFileException>(() => BrotliArchive.Decompress(source, Stream.Null));
        Assert.Equal(offset, error.Offset);
        Assert.Contains(expected, error.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void RawBlockTruncationAndLargeWindowAreDistinguished() {
        byte[] raw = Fixture("uncompressed.br");
        using var truncated = new MemoryStream(raw, 0, raw.Length - 2);
        var error = Assert.Throws<OfficeInvalidFileException>(() => BrotliArchive.Decompress(truncated, Stream.Null));
        Assert.Equal(raw.Length - 2, error.Offset);
        Assert.Contains("more compressed input", error.Message, StringComparison.Ordinal);
        // brotli --large_window=25 on the ASCII text "payload".
        using var largeWindow = new MemoryStream(new byte[] { 0x11, 0x19, 0x0C, 0, 2, 0x70, 0x61, 0x79, 0x6C, 0x6F, 0x61, 0x64, 3 });
        Assert.Throws<NotSupportedException>(() => BrotliArchive.Decompress(largeWindow, Stream.Null));
    }

    [Fact]
    public void FailedFinalReadRetainsDecodedWorkInTheSharedBudget() {
        var budget = new ArchiveOperationBudget();
        using var source = new MemoryStream(Fixture("uncompressed.br").Concat(new byte[] { 0 }).ToArray());
        using var output = new MemoryStream();
        Assert.Throws<OfficeInvalidFileException>(() => BrotliArchive.Decompress(source, output, new() { OperationBudget = budget }));
        Assert.Equal(2048, budget.Usage.ExpandedBytes);
        Assert.True(budget.Usage.DecompressionWorkBytes >= 2048);
        Assert.Equal(0, budget.Usage.SelectedBytes);
        Assert.Equal(0, output.Length);
    }

    [Fact]
    public void AFailedReadChargesTheCommandsItDecodedAndKeepsItsError() {
        // One command that copies a dictionary word, and then nothing or a byte that doesn't belong to the stream.
        byte[] valid = { 0x22, 0x00, 0x20, 0xC2, 0x00, 0x00, 0x00, 0x11, 0x14, 0x90, 0x04, 0x00 };
        byte[] trailing = valid.Concat(new byte[] { 0 }).ToArray();
        long decoded = Work(valid, long.MaxValue, out Exception? error);
        Assert.Null(error);

        Assert.Equal(decoded, Work(trailing, long.MaxValue, out error));
        Assert.IsType<ManagedBrotliFormatException>(error);

        // Refusing the last charge doesn't replace the reason for the failure.
        Work(trailing, decoded - 1, out error);
        Assert.IsType<ManagedBrotliFormatException>(error);

        static long Work(byte[] bytes, long limit, out Exception? error) {
            long work = 0;
            using var stream = new ManagedBrotliReadStream(new MemoryStream(bytes, writable: false), 1 << 20, chargeWork: count => {
                if (work + count > limit) throw new InvalidOperationException("refused");
                work += count;
            });
            error = Record.Exception(() => stream.CopyTo(Stream.Null));
            return work;
        }
    }

    [Fact]
    public void DecodeRespectsInputWindowOutputAndOperationLimits() {
        byte[] encoded = Fixture("metadata.br");
        Check(new() { MaxInputBytes = encoded.Length - 1 }, "MaxInputBytes");
        Check(new() { MaxWindowBytes = (1 << 22) - 17 }, "MaxWindowBytes");
        Check(new() { MaxExpandedBytes = 10 }, "MaxExpandedBytes");
        Check(new() { MaxDecompressionWorkBytes = 3 }, "MaxDecompressionWorkBytes");
        Check(new() { OperationBudget = new(new() { MaxSelectedBytes = 10 }) }, "Operation.MaxSelectedBytes");
        using var metadata = new MemoryStream(encoded);
        var metadataError = Assert.Throws<OfficeLimitExceededException>(() =>
            ArchiveReader.Open(metadata, new() { MaxMetadataBytes = 3 }, default, "member.txt.br"));
        Assert.Equal("MaxMetadataBytes", metadataError.LimitName);

        var operation = new ArchiveOperationBudget();
        using var source = new ShortReads(encoded);
        using var output = new MemoryStream();
        long length = BrotliArchive.Decompress(source, output, new() { OperationBudget = operation });
        Assert.Equal(Encoding.ASCII.GetBytes("name,value\nalpha,1\n"), output.ToArray());
        Assert.Equal(output.Length, length);
        Assert.Equal(encoded.Length, operation.Usage.InputBytes);
        Assert.Equal(length, operation.Usage.ExpandedBytes);
        Assert.Equal(length, operation.Usage.SelectedBytes);

        void Check(ArchiveDecompressionOptions options, string limit) {
            using var input = new MemoryStream(encoded);
            using var sink = new MemoryStream();
            var error = Assert.Throws<OfficeLimitExceededException>(() => BrotliArchive.Decompress(input, sink, options));
            Assert.Equal(limit, error.LimitName);
            Assert.Equal(0, sink.Length);
        }
    }

    [Theory]
    [InlineData(ArchiveCompressionLevel.Fastest, "1D838CBD10EAC3CA552C16F3D12DAF0EE6AF811DFA528779B9351D67A36AE727")]
    [InlineData(ArchiveCompressionLevel.Fast, "3193E645261EF1266AD850AA3768759AAB48C5C551134E31CC804B985E0C4C26")]
    [InlineData(ArchiveCompressionLevel.Default, "6C600524EECDAFA07FEE577058A1F201F5EFCCC681B08CC6F02E31E212D1C896")]
    [InlineData(ArchiveCompressionLevel.Best, "2649995316032241612078985BED5CFF44736FDD5F0A3280A82BBF3C71A0D5D9")]
    [InlineData(ArchiveCompressionLevel.Smallest, "D4A9FA6A9C588742534C74067A721D2089734E1720B08508C7F608EFE094DF5A")]
    public void EncoderDigestAndOutputAreIndependentOfWriteBoundaries(ArchiveCompressionLevel level, string sha256) {
        byte[] plain = WriterPayload();
        using var input = new MemoryStream(plain);
        using var encoded = new MemoryStream();
        BrotliArchive.Compress(input, encoded, level, default);
        byte[] expected = encoded.ToArray();
        Assert.Equal(sha256, Hash(expected));
        Assert.True(expected.Length < plain.Length / 2);

        using var split = new MemoryStream();
        using (Stream writer = BrotliArchive.CreateWriter(split, level, leaveOpen: true)) {
            for (int i = 0; i < plain.Length; i += 7777) {
                writer.Write(plain, i, Math.Min(7777, plain.Length - i));
                writer.Flush();
            }
        }
        Assert.Equal(expected, split.ToArray());
        split.Position = 0;
        using var decoded = new MemoryStream();
        Assert.Equal(plain.Length, BrotliArchive.Decompress(split, decoded));
        Assert.Equal(plain, decoded.ToArray());
    }

    [Fact]
    public void NamedTarUsesExistingPlanningVerificationExtractionAndReader() {
        const string archiveName = "payload.TAR.BR";
        const string member = "docs/zażółć.txt";
        byte[] plain = Encoding.UTF8.GetBytes("Brotli wrapped TAR\n");
        using var packed = new MemoryStream();
        TestArchives.Write(ArchiveFormat.TarBrotli, packed, new[] { ArchiveWriteEntry.File(member, plain) });

        packed.Position = 1;
        Assert.Null(ArchiveReader.Detect(packed));
        Assert.Throws<NotSupportedException>(() => ArchiveReader.Open(packed));
        using var inspection = ArchiveReader.Open(packed, null, default, archiveName);
        Assert.Equal(1, packed.Position);
        Assert.Equal(ArchiveFormat.TarBrotli, inspection.Format);
        ArchiveEntry entry = Assert.Single(inspection.Entries);
        Assert.Equal(member, entry.RawName);
        ArchiveReadPlan plan = inspection.PlanRead(new[] { entry.Ordinal });
        Assert.Equal(plain.Length, plan.SelectedBytes);
        Assert.Equal(0, plan.DecodedBytes);
        var verification = Assert.Single(inspection.Verify().Members);
        Assert.Equal(ArchiveVerificationStatus.Verified, verification.Status);
        Assert.Equal(ArchiveIntegrityChecks.Structure, verification.IntegrityChecks);
        using (var result = inspection.OpenRead(entry.Ordinal))
        using (var decoded = new MemoryStream()) {
            result.CopyTo(decoded);
            Assert.Equal(plain, decoded.ToArray());
        }

        using var directories = new ArchiveFixtures();
        string path = Path.Combine(directories.Root, archiveName);
        File.WriteAllBytes(path, packed.ToArray());
        Assert.Throws<NotSupportedException>(() => ArchiveReader.Extract(path, directories.Destination,
            new() { AllowedFormats = new[] { ArchiveFormat.Brotli } }));
        Assert.False(Directory.Exists(directories.Destination));
        var extracted = ArchiveReader.Extract(path, directories.Destination,
            new() { AllowedFormats = new[] { ArchiveFormat.TarBrotli } });
        Assert.Equal(ArchiveFormat.TarBrotli, extracted.Format);
        Assert.Equal(plain, File.ReadAllBytes(Path.Combine(directories.Destination, member)));

        var reader = new OfficeDocumentReaderBuilder().AddPlainTextHandlers().AddArchiveHandler().Build();
        packed.Position = 0;
        var chunk = Assert.Single(reader.Enumerate(packed, archiveName, new() { ComputeHashes = false }).ToArray());
        Assert.Equal(archiveName + "::" + member, chunk.Location.Path);
        Assert.Contains("Brotli wrapped TAR", chunk.Text);
    }

    [Fact]
    public void NamedSingleFileUsesTheInnerNameAndTarSuffixRequiresTar() {
        const string name = "notes.txt.br";
        using var source = new ShortReads(Fixture("dictionary.br"));
        using var inspection = ArchiveReader.Open(source, null, default, name);
        Assert.Equal(ArchiveFormat.Brotli, inspection.Format);
        Assert.Equal("notes.txt", Assert.Single(inspection.Entries).RawName);

        byte[] bytes = Fixture("dictionary.br");
        using var directories = new ArchiveFixtures();
        using (var input = new MemoryStream(bytes)) {
            var extraction = ArchiveReader.Extract(input, directories.Destination,
                new() { AllowedFormats = new[] { ArchiveFormat.Brotli }, SourceName = name });
            Assert.Equal(ArchiveFormat.Brotli, extraction.Format);
            Assert.Equal("internationalization", File.ReadAllText(Path.Combine(directories.Destination, "notes.txt")));
        }

        using var mismatch = new MemoryStream(bytes);
        Assert.Throws<OfficeInvalidFileException>(() => ArchiveReader.Open(mismatch, null, default, "notes.tar.br"));

        var reader = new OfficeDocumentReaderBuilder().AddPlainTextHandlers().AddArchiveHandler().Build();
        using var packed = new MemoryStream(bytes);
        var chunk = Assert.Single(reader.Enumerate(packed, name, new() { ComputeHashes = false }).ToArray());
        Assert.Equal(name + "::notes.txt", chunk.Location.Path);
        Assert.Contains("internationalization", chunk.Text);

        // An explicitly named TAR accepts a lone zero terminator, as plain TAR does.
        using var zeros = new MemoryStream(new byte[512]);
        using var compressedZeros = new MemoryStream();
        BrotliArchive.Compress(zeros, compressedZeros);
        using var zeroFile = ArchiveReader.Open(compressedZeros, null, default, "zeros.bin.br");
        Assert.Equal(ArchiveFormat.Brotli, zeroFile.Format);
        Assert.Equal(512, Assert.Single(zeroFile.Entries).Length);
        using var emptyTar = ArchiveReader.Open(compressedZeros, null, default, "empty.tar.br");
        Assert.Equal(ArchiveFormat.TarBrotli, emptyTar.Format);
        Assert.Empty(emptyTar.Entries);
    }

    internal static byte[] WriterPayload() {
        var payload = new StringBuilder();
        for (int i = 0; i < 16000; i++) {
            payload.AppendFormat(CultureInfo.InvariantCulture, "record {0:D2},value {1:D2},Brotli round trip ✓\n", i % 97, i % 31);
        }
        return Encoding.UTF8.GetBytes(payload.ToString());
    }

    private static byte[] Fixture(string name) =>
        File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Fixtures", "IndependentBrotli", name));

    private static string Hash(byte[] bytes) {
        using var sha = SHA256.Create();
        return BitConverter.ToString(sha.ComputeHash(bytes)).Replace("-", "");
    }

    private sealed class ShortReads : MemoryStream {
        internal ShortReads(byte[] bytes) : base(bytes, writable: false) { }
        public override bool CanSeek => false;
        public override int Read(byte[] buffer, int offset, int count) => base.Read(buffer, offset, Math.Min(7, count));
    }
}
