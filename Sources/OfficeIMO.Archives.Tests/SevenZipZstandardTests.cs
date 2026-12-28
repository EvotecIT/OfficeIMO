namespace OfficeIMO.Archives.Tests;

public sealed class SevenZipZstandardTests {
    [Fact]
    public void ReadsASolidFolderFromAnotherProgram() {
        using var archive = ArchiveReader.Open(new MemoryStream(Fixture("solid.7z"), writable: false));

        Assert.Equal(new[] { "numbers.txt", "noise.bin" }, archive.Entries.Select(entry => entry.Path));
        Assert.All(archive.Entries, entry => Assert.Equal(ArchiveCompression.Zstandard, entry.Compression));
        Assert.All(archive.Verify().Members, member => Assert.Equal(ArchiveVerificationStatus.Verified, member.Status));
        using var noise = new MemoryStream();
        archive.CopyTo(1, noise);
        Assert.Equal(Noise(), noise.ToArray());
    }

    [Fact]
    public void UndoesABranchFilterAfterZstandard() {
        Assert.Equal(Calls(), Assert.Single(ArchiveFormatReader.ReadSevenZip(Fixture("branch.7z"))).Data);
    }

    [Fact]
    public void ReadsAnEncryptedFolder() {
        var options = new ArchiveMemberReadOptions { Password = "secret" };
        Assert.Equal(new[] { Noise(), Numbers() }, ArchiveFormatReader.ReadSevenZip(Fixture("encrypted.7z"), options).Select(member => member.Data));
    }

    [Fact]
    public void TheDeclaredSizeCountsOnceTowardsTheExpansionLimit() {
        int expanded = Numbers().Length + Noise().Length;
        var options = new ArchiveMemberReadOptions { MaxExpandedBytes = expanded };
        Assert.Equal(new[] { Noise(), Numbers() }, ArchiveFormatReader.ReadSevenZip(Fixture("solid.7z"), options).Select(member => member.Data));

        options.MaxExpandedBytes = expanded - 1;
        Assert.Equal(nameof(options.MaxExpandedBytes), Assert.Throws<OfficeLimitExceededException>(() =>
            ArchiveFormatReader.ReadSevenZip(Fixture("solid.7z"), options)).LimitName);
    }

    [Fact]
    public void TheWindowLimitApplies() {
        var options = new ArchiveMemberReadOptions { MaxWindowBytes = 1024 };
        Assert.Equal(nameof(options.MaxWindowBytes), Assert.Throws<OfficeLimitExceededException>(() =>
            ArchiveFormatReader.ReadSevenZip(Fixture("solid.7z"), options)).LimitName);
    }

    [Theory]
    [InlineData(32)]
    [InlineData(38)]
    [InlineData(20_000)]
    public void DamagedFramesAreRefused(int position) {
        byte[] source = Fixture("solid.7z");
        source[position] ^= 0x55;
        Assert.Throws<OfficeInvalidFileException>(() => ArchiveFormatReader.ReadSevenZip(source));
    }

    [Theory]
    [InlineData(true, ArchiveIntegrityChecks.Checksum)]
    [InlineData(false, ArchiveIntegrityChecks.None)]
    public void FrameChecksumsCountWhenTheContainerHasNone(bool hasChecksum, ArchiveIntegrityChecks expected) {
        // One raw block with the five letters. Our encoder adds a checksum to its frames.
        byte[] packed = { 0x28, 0xB5, 0x2F, 0xFD, 0x20, 5, 0x29, 0, 0, (byte)'h', (byte)'e', (byte)'l', (byte)'l', (byte)'o' };
        if (hasChecksum) {
            using var frame = new MemoryStream();
            ArchiveCodec.Compress(new MemoryStream(Encoding.ASCII.GetBytes("hello")), frame, ArchiveCompression.Zstandard);
            packed = frame.ToArray();
        }
        byte[] header = new byte[] { 1, 4, 6, 0, 1, 9, (byte)packed.Length, 0, 7, 0x0B, 1, 0, 1, 4, 4, 0xF7, 0x11, 1, 0x0C, 5, 0, 0, 5, 1, 0x11, 5, 0 }
            .Concat(Encoding.Unicode.GetBytes("a\0")).Concat(new byte[] { 0, 0 }).ToArray();
        byte[] start = BitConverter.GetBytes((long)packed.Length).Concat(BitConverter.GetBytes((long)header.Length)).Concat(BitConverter.GetBytes(Crc(header))).ToArray();
        byte[] source = new byte[] { (byte)'7', (byte)'z', 0xBC, 0xAF, 0x27, 0x1C, 0, 4 }
            .Concat(BitConverter.GetBytes(Crc(start))).Concat(start).Concat(packed).Concat(header).ToArray();

        using var archive = ArchiveReader.Open(new MemoryStream(source, writable: false));
        ArchiveMemberVerification member = Assert.Single(archive.Verify().Members);
        Assert.Equal(ArchiveVerificationStatus.Verified, member.Status);
        Assert.Equal(expected, member.IntegrityChecks & ArchiveIntegrityChecks.Checksum);
    }

    private static uint Crc(byte[] bytes) => OfficeIMO.Drawing.OfficeCrc32.Compute(bytes, 0, bytes.Length);

    private static byte[] Numbers() => Encoding.ASCII.GetBytes(string.Concat(Enumerable.Range(1, 4000).Select(number => number + "\n")));

    private static byte[] Noise() {
        var bytes = new byte[20_000];
        long value = 1;
        for (int index = 0; index < bytes.Length; index++) {
            value = (value * 1103515245 + 12345) & 0x7fffffff;
            bytes[index] = (byte)(value >> 16);
        }
        return bytes;
    }

    /// <summary>x86 calls from many places to nearby targets.</summary>
    private static byte[] Calls() {
        var bytes = new List<byte> { (byte)'M', (byte)'Z' };
        for (int index = 0; index < 4000; index++) {
            int distance = 0x1000 - 5 * (index + 1) - 3 * index;
            bytes.AddRange(new byte[] { 0xE8, (byte)distance, (byte)(distance >> 8), (byte)(distance >> 16), (byte)(distance >> 24),
                (byte)(index & 127), (byte)(index >> 7 & 127), 0x55 });
        }
        return bytes.ToArray();
    }

    private static byte[] Fixture(string name) =>
        File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Fixtures", "IndependentSevenZipZstandard", name));
}
