using OfficeIMO.Archives.Compression;
using System.Buffers.Binary;
using System.Security.Cryptography;

namespace OfficeIMO.Archives.Tests;

public sealed class Lz4ArchiveTests {
    [Theory]
    [InlineData("text.lz4", 14450, "4D865F7F194BB91DD46C23DB5ABC46CD2FDF4480222C1598AC28676CBECFCD20")]
    [InlineData("raw.lz4", 4096, "DC171D3F5761A8D3D80F49D5133CB37B37D3EF86E20F72C02929F59B2E3AD947")]
    [InlineData("linked.lz4", 131072, "641C5F69A840BD1399281DEBF0CFC1E7FC4BA7EFC01743262451E98178F3D1AF")]
    public void ReadsProducerCompressedRawAndLinkedBlocks(string fixture, int length, string sha256) {
        using var input = new MemoryStream(ReadFixture(fixture));
        using var output = new MemoryStream();
        var budget = new ArchiveOperationBudget();

        Lz4ReadResult result = Lz4Archive.Decompress(input, output, new ArchiveDecompressionOptions { OperationBudget = budget });

        Assert.Equal(1, result.FrameCount);
        Assert.Equal(0, result.SkippableFrameCount);
        Assert.Equal(length, result.Length);
        using var hash = SHA256.Create();
        Assert.Equal(sha256, BitConverter.ToString(hash.ComputeHash(output.ToArray())).Replace("-", ""));
        Assert.Equal(length, budget.Usage.ExpandedBytes);
        Assert.Equal(length, budget.Usage.SelectedBytes);
        Assert.Equal(input.Length, input.Position);
    }

    [Fact]
    public void LeadingAndInterleavedSkippableFramesPreserveDataFrameOrder() {
        byte[] input = SkippableFrame.Concat(ReadFixture("text.lz4"))
            .Concat(SkippableFrame).Concat(ReadFixture("raw.lz4")).ToArray();
        using var output = new MemoryStream();

        Lz4ReadResult result = Lz4Archive.Decompress(new MemoryStream(input), output);

        Assert.Equal(2, result.FrameCount);
        Assert.Equal(2, result.SkippableFrameCount);
        Assert.Equal(14450 + 4096, result.Length);
        using var hash = SHA256.Create();
        Assert.Equal("BD7187C18B010A3096C8DBD72DDF0883A7F5C32D8FB405FA97615985B1DF651C", BitConverter.ToString(hash.ComputeHash(output.ToArray())).Replace("-", ""));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void LinkedMatchesKeepHistoryWhenRawOrCompressedBlockGrowsTheBuffer(bool growOnRawBlock) {
        const string prefix = "abcdefghijklmnop";
        string middle = growOnRawBlock ? new string('z', 32) : string.Empty;
        byte[] tail = Encoding.ASCII.GetBytes("QRSTU");
        string expected = prefix + middle + "abcdefghijklQRSTU";
        using var encoded = new MemoryStream();
        using (var frame = new BinaryWriter(encoded, Encoding.UTF8, leaveOpen: true)) {
            frame.Write(new byte[] { 0x04, 0x22, 0x4d, 0x18, 0x40, 0x40, 0xc0 }); // Linked 64 KiB blocks.
            WriteRaw(prefix);
            if (growOnRawBlock) WriteRaw(middle);
            frame.Write(9u);
            frame.Write((byte)0x08); // Zero literals and a 12-byte match into the first raw block.
            frame.Write((ushort)(prefix.Length + middle.Length));
            frame.Write((byte)0x50);
            frame.Write(tail);
            frame.Write(0u);

            void WriteRaw(string value) {
                byte[] bytes = Encoding.ASCII.GetBytes(value);
                frame.Write(0x80000000u | (uint)bytes.Length);
                frame.Write(bytes);
            }
        }

        encoded.Position = 0;
        using var output = new MemoryStream();
        Lz4Archive.Decompress(encoded, output, new ArchiveDecompressionOptions { MaxEntryBytes = expected.Length });
        Assert.Equal(expected, Encoding.ASCII.GetString(output.ToArray()));
    }

    [Fact]
    public void InspectionDetectsTarLz4AfterSharedSkippableMagicAndReturnsVerifiedMembers() {
        byte[] fixture = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Fixtures", "IndependentTarWrappers", "archive.tar.lz4"));
        using var input = new MemoryStream(SkippableFrame.Concat(fixture).ToArray());
        using ArchiveReader archive = ArchiveReader.Open(input);
        Assert.Equal(ArchiveFormat.TarLz4, archive.Format);

        ArchiveEntry member = Assert.Single(archive.Entries, entry => entry.RawName == "docs/text.txt");
        ArchiveMemberVerification result = Assert.Single(archive.Verify(new[] { member.Ordinal }).Members);
        Assert.Equal(ArchiveVerificationStatus.Verified, result.Status);
        Assert.Equal(ArchiveIntegrityChecks.Structure | ArchiveIntegrityChecks.Checksum, result.IntegrityChecks);
        using var payload = new MemoryStream();
        archive.CopyTo(member.Ordinal, payload);
        Assert.StartsWith("Line 0 of the harbour log", Encoding.UTF8.GetString(payload.ToArray()));
        Assert.Equal(0, input.Position);
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(true, false)]
    [InlineData(false, true)]
    [InlineData(true, true)]
    public void LeadingSkippableHeadersAreChargedDuringCodecDetection(bool extracting, bool useSharedLimit) {
        const long maximum = 16;
        var budget = new ArchiveOperationBudget(new() {
            MaxDecompressionWorkBytes = useSharedLimit ? maximum : long.MaxValue
        });
        long localMaximum = useSharedLimit ? long.MaxValue : maximum;
        using var input = new MemoryStream(SkippableFrame.Concat(SkippableFrame).Concat(SkippableFrame)
            .Concat(ReadFixture("text.lz4")).ToArray());
        using var output = new ArchiveFixtures();

        var error = Assert.Throws<OfficeInspectionResourceLimitException>(() => {
            if (extracting) ArchiveReader.Extract(input, output.Destination, new() {
                OperationBudget = budget, MaxDecompressionWorkBytes = localMaximum
            });
            else {
                using var archive = ArchiveReader.Open(input, new() {
                    OperationBudget = budget, MaxDecompressionWorkBytes = localMaximum
                });
            }
        });
        Assert.Equal(useSharedLimit ? "Operation.MaxDecompressionWorkBytes" : "MaxDecompressionWorkBytes", error.LimitName);
        Assert.Equal(maximum, budget.Usage.DecompressionWorkBytes);
        Assert.Equal(0, budget.Usage.ExpandedBytes);
        Assert.False(Directory.Exists(output.Destination));
    }

    [Theory]
    [InlineData("descriptor", "the frame descriptor checksum")]
    [InlineData("block", "the block checksum")]
    [InlineData("content", "the frame content checksum")]
    public void ChecksumFailuresReportTheStoredChecksumOffset(string field, string expected) {
        byte[] bytes = ReadFixture("text.lz4");
        int offset = field switch {
            "descriptor" => 14,
            "block" => 19 + (int)(BinaryPrimitives.ReadUInt32LittleEndian(bytes.AsSpan(15)) & 0x7FFFFFFF),
            _ => bytes.Length - 4
        };
        bytes[offset] ^= 1;

        ArchiveCorruptionException error = Assert.Throws<ArchiveCorruptionException>(() =>
            Lz4Archive.Decompress(new MemoryStream(bytes), Stream.Null));

        Assert.Equal("LZ4", error.Format);
        Assert.Equal(offset, error.Offset);
        Assert.Equal(expected, error.Expected);
    }

    [Fact]
    public void DecodesOverlappingAndShortMatchesAtEveryDistanceUpToTheBlockEnd() {
        // One block whose matches cover distances 1 to 40 and lengths from 4 to 70, so overlapping matches, word-sized
        // copies and the last bytes of an exactly sized output are all decoded.
        var random = new Random(3);
        var block = new List<byte>();
        var expected = new List<byte>();
        int[] lengths = { 4, 7, 8, 9, 15, 16, 17, 31, 33, 64, 70 };
        void Literals(int count, int matchLength) {
            block.Add((byte)(Math.Min(count, 15) << 4 | Math.Min(matchLength - 4, 15)));
            if (count >= 15) block.Add((byte)(count - 15));
            for (int index = 0; index < count; index++) {
                byte value = (byte)random.Next(256);
                block.Add(value);
                expected.Add(value);
            }
        }
        for (int distance = 1; distance <= 40; distance++) {
            foreach (int length in lengths) {
                Literals(distance <= expected.Count ? random.Next(3) : distance, length);
                block.Add((byte)distance);
                block.Add(0);
                if (length - 4 >= 15) block.Add((byte)(length - 4 - 15));
                for (int index = 0; index < length; index++) expected.Add(expected[expected.Count - distance]);
            }
        }
        Literals(12, 4);
        byte[] packed = block.ToArray(), data = expected.ToArray();

        Assert.Equal(data, Lz4FrameDecoder.DecodeRaw(packed, data.Length, default));

        byte[] frame = ReadFixture("raw.lz4").Take(7)
            .Concat(BitConverter.GetBytes(packed.Length)).Concat(packed)
            .Concat(new byte[4])
            .Concat(BitConverter.GetBytes(XxHash32.Compute(data, 0, data.Length))).ToArray();
        using var output = new MemoryStream();
        Lz4Archive.Decompress(new MemoryStream(frame), output);
        Assert.Equal(data, output.ToArray());
    }

    [Fact]
    public void ZeroMatchDistanceFailsAtTheDistanceField() {
        byte[] frame = ReadFixture("raw.lz4").Take(7).Concat(new byte[] {
            4, 0, 0, 0,       // Packed block length.
            0x10, 0x41, 0, 0  // One literal, then an invalid zero-distance match.
        }).ToArray();

        ArchiveCorruptionException error = Assert.Throws<ArchiveCorruptionException>(() =>
            Lz4Archive.Decompress(new MemoryStream(frame), Stream.Null));

        Assert.Equal(13, error.Offset);
        Assert.Contains("match distance", error.Expected);
    }

    [Theory]
    [InlineData(nameof(ArchiveDecompressionOptions.MaxEntryBytes))]
    [InlineData(nameof(ArchiveDecompressionOptions.MaxWindowBytes))]
    [InlineData(nameof(ArchiveDecompressionOptions.MaxDecompressionWorkBytes))]
    public void LimitsRejectOutputBeforeItIsPublished(string limit) {
        var options = new ArchiveDecompressionOptions();
        switch (limit) {
            case nameof(ArchiveDecompressionOptions.MaxEntryBytes): options.MaxEntryBytes = 100; break;
            case nameof(ArchiveDecompressionOptions.MaxWindowBytes): options.MaxWindowBytes = 65535; break;
            default: options.MaxDecompressionWorkBytes = 64; break;
        }
        using var output = new MemoryStream();
        OfficeInspectionResourceLimitException error = Assert.Throws<OfficeInspectionResourceLimitException>(() =>
            Lz4Archive.Decompress(new MemoryStream(ReadFixture("text.lz4")), output, options));
        Assert.Equal(limit, error.LimitName);
        Assert.Equal(0, output.Length);
    }

    private static byte[] ReadFixture(string file) =>
        File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Fixtures", "IndependentLz4", file));

    // Includes fake Zstandard magic in the opaque data. Detection must skip the whole record.
    private static readonly byte[] SkippableFrame = {
        0x50, 0x2A, 0x4D, 0x18, 4, 0, 0, 0, 0x28, 0xB5, 0x2F, 0xFD
    };
}
