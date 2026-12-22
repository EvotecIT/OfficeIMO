using OfficeIMO.Archives.Compression;
using OfficeIMO.Drawing;

namespace OfficeIMO.Archives.Tests;

public sealed class PpmdTests {
    private const string Password = "fixture";
    private const string Phrase = "abracadabra abracadabra";
    // The phrase at order 4: variant H with 64 KiB and variant I with 1 MiB of model memory.
    private static readonly byte[] SevenZipStream = { 0, 0x61, 0x03, 0x7c, 0x3b, 0x10, 0x5f, 0xee, 0x10, 0x33, 0xf6, 0xd0, 0xcf, 0, 0 };
    private static readonly byte[] SevenZipProperties = { 4, 0, 0, 1, 0 };
    private static readonly byte[] ZipStream = { 3, 0, 0x61, 0x03, 0x7c, 0x12, 0x0c, 0xe5, 0x13, 0xae, 0x56, 0x23, 0xb5, 0xe6, 0x93, 0xb7, 0 };

    // The letters fill a small arena: 7z and variant-i-restart start the model again, variant-i-trim cuts it back.
    [Theory]
    [InlineData("variant-h-solid.7z", null, "letters-short.txt", "lines.txt", "ramp.bin")]
    [InlineData("variant-h-delta.7z", null, "ramp.bin")]
    [InlineData("variant-h-aes.7z", Password, "lines.txt")]
    [InlineData("variant-i-restart.zip", null, "letters.txt", "lines.txt")]
    [InlineData("variant-i-trim.zip", null, "letters.txt")]
    [InlineData("variant-i-zipcrypto.zip", Password, "lines.txt")]
    [InlineData("variant-i-aes.zip", Password, "lines.txt")]
    public void ReadsAndExtractsNativeArchives(string name, string? password, params string[] members) {
        byte[] source = Fixture(name);
        using var reader = ArchiveReader.Open(new MemoryStream(source, writable: false), new ArchiveReaderOptions { Password = password });
        Assert.Equal(members, reader.Entries.Select(entry => entry.RawName));
        Assert.All(reader.Entries, entry => {
            Assert.True(entry.CanRead);
            Assert.Equal(ArchiveCompression.Ppmd, entry.Compression);
        });
        Assert.All(reader.Verify().Members, member => Assert.Equal(ArchiveVerificationStatus.Verified, member.Status));
        using (ArchiveReadBatch batch = reader.ReadMembers(new[] { members.Length - 1 }, long.MaxValue))
            Assert.Equal(Member(members[members.Length - 1]), ReadAll(Assert.Single(batch.Members).Content));

        using var output = new ArchiveFixtures();
        ArchiveReader.Extract(output.Package(source), output.Destination, new ArchiveExtractionOptions { Password = password });
        Assert.All(members, member => Assert.Equal(Member(member), File.ReadAllBytes(Path.Combine(output.Destination, member))));
    }

    [Theory]
    [InlineData("variant-h-aes.7z")]
    [InlineData("variant-i-zipcrypto.zip")]
    [InlineData("variant-i-aes.zip")]
    public void AWrongPasswordIsReportedAsOne(string name) {
        Assert.Throws<OfficePasswordException>(() => {
            using var reader = ArchiveReader.Open(new MemoryStream(Fixture(name), writable: false), new ArchiveReaderOptions { Password = "other" });
            reader.CopyTo(0, Stream.Null);
        });
    }

    [Fact]
    public void ADamagedMemberFailsItsChecksum() {
        byte[] zip = Fixture("variant-i-trim.zip"), sevenZip = Fixture("variant-h-solid.7z");
        zip[zip.Length / 2] ^= 1;
        sevenZip[sevenZip.Length / 2] ^= 1;
        foreach (byte[] source in new[] { zip, sevenZip }) {
            using var reader = ArchiveReader.Open(new MemoryStream(source, writable: false));
            Assert.Throws<OfficeInvalidFileException>(() => reader.CopyTo(0, Stream.Null));
        }
    }

    [Fact]
    public void EveryTruncatedStreamIsRefusedAndBitErrorsNeverPassUnnoticed() {
        foreach (bool zip in new[] { false, true }) {
            byte[] stream = zip ? ZipStream : SevenZipStream;
            Assert.Equal(Phrase, Decode(stream, zip));
            if (zip) {
                // Only the end mark can reveal a length that is off by one; 7z leaves that to the folder checksum.
                Assert.Throws<OfficeInvalidFileException>(() => Decode(stream, zip, Phrase.Length - 1));
                Assert.Throws<OfficeInvalidFileException>(() => Decode(stream, zip, Phrase.Length + 1));
            }
            Assert.Throws<OfficeInvalidFileException>(() => Decode(stream.Append((byte)0).ToArray(), zip));
            for (int length = 0; length < stream.Length; length++)
                Assert.Throws<OfficeInvalidFileException>(() => Decode(stream.Take(length).ToArray(), zip));
            // The ZIP parameters come first and are covered by UnsupportedParametersAreExplicit.
            for (int bit = zip ? 16 : 0; bit < 8 * stream.Length; bit++) {
                byte[] damaged = (byte[])stream.Clone();
                damaged[bit / 8] ^= (byte)(1 << bit % 8);
                try {
                    Assert.NotEqual(Phrase, Decode(damaged, zip));
                } catch (OfficeInvalidFileException) {
                }
            }
        }
    }

    [Theory]
    [InlineData(0x2003, typeof(NotSupportedException))]
    [InlineData(0x3003, typeof(NotSupportedException))]
    [InlineData(0x0000, typeof(OfficeInvalidFileException))]
    public void UnsupportedParametersAreExplicit(int parameters, Type failure) {
        byte[] stream = (byte[])ZipStream.Clone();
        stream[0] = (byte)parameters;
        stream[1] = (byte)(parameters >> 8);
        Assert.Throws(failure, () => { Decode(stream, zip: true); });
    }

    [Theory]
    [InlineData(1, 65536u)]
    [InlineData(65, 65536u)]
    [InlineData(4, 2047u)]
    [InlineData(4, uint.MaxValue - 35)]
    public void SevenZipParametersOutsideTheFormatAreRefused(int order, uint memory) =>
        Assert.Throws<OfficeInvalidFileException>(() => ArchiveReader.Open(new MemoryStream(WithModel(order, memory), writable: false)));

    [Fact]
    public void ModelMemoryObservesTheWindowLimit() {
        AssertLimited(Fixture("variant-i-trim.zip"), 1024 * 1024);
        // 7z folders keep the allowance that covers 7-Zip's highest levels. The arena grows with the model, so a large
        // declaration costs nothing by itself.
        AssertLimited(WithModel(2, 300u * 1024 * 1024), 300 * 1024 * 1024);

        static void AssertLimited(byte[] source, long memory) {
            using (var refused = ArchiveReader.Open(new MemoryStream(source, writable: false), new ArchiveReaderOptions { MaxWindowBytes = memory - 1 })) {
                var failure = Assert.Throws<OfficeLimitExceededException>(() => refused.CopyTo(0, Stream.Null));
                Assert.Equal(nameof(ArchiveReaderOptions.MaxWindowBytes), failure.LimitName);
            }
            using var reader = ArchiveReader.Open(new MemoryStream(source, writable: false), new ArchiveReaderOptions { MaxWindowBytes = memory });
            reader.CopyTo(0, Stream.Null);
        }
    }

    private static string Decode(byte[] stream, bool zip, int length = 23) {
        using var output = new MemoryStream();
        var budget = new ArchiveBlockBudget(new ArchiveLimits(new ArchiveExtractionOptions()));
        var source = new MemoryStream(stream, writable: false);
        if (zip) PpmdDecoder.DecodeZip(source, output.Write, length, budget, default);
        else PpmdDecoder.DecodeSevenZip(source, SevenZipProperties, length, output.Write, budget, default);
        return Encoding.ASCII.GetString(output.ToArray());
    }

    /// <summary>The small Delta archive with other model parameters and matching header checksums.</summary>
    private static byte[] WithModel(int order, uint memory) {
        byte[] source = Fixture("variant-h-delta.7z");
        int header = 32 + (int)BitConverter.ToInt64(source, 12), length = (int)BitConverter.ToInt64(source, 20);
        int coder = header;
        while (source[coder] != 3 || source[coder + 1] != 4 || source[coder + 2] != 1 || source[coder + 3] != 5) coder++;
        source[coder + 4] = (byte)order;
        BitConverter.GetBytes(memory).CopyTo(source, coder + 5);
        BitConverter.GetBytes(Crc(source, header, length)).CopyTo(source, 28);
        BitConverter.GetBytes(Crc(source, 12, 20)).CopyTo(source, 8);
        return source;
    }

    private static uint Crc(byte[] bytes, int offset, int count) => OfficeCrc32.Complete(OfficeCrc32.Append(OfficeCrc32.Begin(), bytes, offset, count));

    private static byte[] Member(string name) {
        if (name == "ramp.bin") return Enumerable.Range(0, 8192).Select(index => (byte)(index / 2 * (3 + index % 2 * 4))).ToArray();
        if (name == "lines.txt")
            return Encoding.ASCII.GetBytes(string.Concat(Enumerable.Range(0, 300).Select(line => $"Line {line}: Harbour lights, chapter {line * 7 % 13}.\r\n")));
        var letters = new byte[name == "letters.txt" ? 60000 : 30000];
        uint state = 1;
        for (int i = 0; i < letters.Length; i++) {
            state = unchecked(state * 1103515245 + 12345);
            uint value = state >> 16 & 255;
            letters[i] = (byte)(value < 160 ? 'a' : value < 220 ? 'b' : value < 245 ? 'c' : value < 253 ? 'd' : 'e');
        }
        return letters;
    }

    private static byte[] ReadAll(Stream content) {
        using var copy = new MemoryStream();
        content.CopyTo(copy);
        return copy.ToArray();
    }

    private static byte[] Fixture(string name) =>
        File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Fixtures", "IndependentPpmd", name));
}
