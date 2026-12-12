namespace OfficeIMO.Archives.Tests;

public sealed class XzCpuFilterTests {
    [Theory]
    [InlineData("x86-explicit-zero", "x86", 1, XzCheck.Crc32)]
    [InlineData("x86-start-fffffff9-chunks-1", "x86", 1, XzCheck.Crc32)]
    [InlineData("x86-reset-split-1", "x86-reset-split-1", 2, XzCheck.Crc64)]
    [InlineData("arm-reset-split-1", "arm-reset-split-1", 2, XzCheck.Crc64)]
    [InlineData("arm64-reset-split-1", "arm64-reset-split-1", 2, XzCheck.Crc64)]
    [InlineData("arm-start-fffffffc-chunks-3-dictionary-resets", "arm", 1, XzCheck.Crc32)]
    [InlineData("arm64-start-fffffffc-chunks-3-dictionary-resets", "arm64", 1, XzCheck.Crc32)]
    [InlineData("arm64-start-00000ffc", "arm64", 1, XzCheck.Crc32)]
    [InlineData("x86-check-sha256", "x86", 1, XzCheck.Sha256)]
    [InlineData("x86-check-none", "x86", 1, XzCheck.None)]
    [InlineData("bcj-delta-lzma2", "filter-chain", 1, XzCheck.Crc32)]
    [InlineData("delta-bcj-lzma2", "filter-chain", 1, XzCheck.Crc32)]
    [InlineData("bcj-two-delta-lzma2", "filter-chain", 1, XzCheck.Crc32)]
    [InlineData("two-bcj-lzma2", "multiple-bcj", 1, XzCheck.Crc32)]
    [InlineData("three-bcj-lzma2", "multiple-bcj", 1, XzCheck.Crc32)]
    public void RestoresReferenceBytesAndVerifiesBlockChecks(string fixture, string expected, int blocks, XzCheck check) {
        using var source = new MemoryStream(Read(fixture + ".xz"), writable: false);
        using var output = new MemoryStream();

        XzReadResult result = XzArchive.Decompress(source, output);

        Assert.Equal(Read(expected + ".bin"), output.ToArray());
        Assert.Equal(output.Length, result.Length);
        Assert.Equal(source.Length, source.Position);
        Assert.Equal(blocks, result.BlockCount);
        Assert.Equal(check, result.Check);
    }

    [Theory]
    [InlineData("x86-offset-switch", "x86", 1, 3, XzCheck.Crc32)]
    [InlineData("concatenated-streams", "filter-chain", 2, 2, XzCheck.Crc64)]
    public void EachBlockUsesItsOwnStartEvenAcrossPaddedStreams(string fixture, string expected, int streams, int blocks, XzCheck check) {
        using var source = new MemoryStream(Read(fixture + ".xz"), writable: false);
        using var output = new MemoryStream();

        XzReadResult result = XzArchive.Decompress(source, output);

        byte[] plain = Read(expected + ".bin");
        Assert.Equal(Enumerable.Repeat(plain, blocks).SelectMany(bytes => bytes).ToArray(), output.ToArray());
        Assert.Equal(streams, result.StreamCount);
        Assert.Equal(blocks, result.BlockCount);
        Assert.Equal(check, result.Check);
    }

    [Fact]
    public void RestoresMixedCpuFiltersBeforeReadingTarMembers() {
        IReadOnlyList<ArchiveMemberData> files = ArchiveFormatReader.ReadTar(Read("mixed-cpus.tar.xz"));

        Assert.Equal(new[] { "arm.bin", "arm64.bin", "x86.bin" }, files.Select(file => file.RelativePath));
        foreach (ArchiveMemberData file in files) Assert.Equal(Read(file.RelativePath), file.Data);
    }

    [Fact]
    public void PreservesFilterStateAcrossBufferBoundariesWithFragmentedInput() {
        byte[] expected = Enumerable.Repeat((byte)0x90, 150_000).ToArray();
        var call = new byte[] { 0xe8, 2, 0, 0, 0 };
        foreach (int offset in new[] { 8190, 16381, 65534, 131069, 149995 }) call.CopyTo(expected, offset);
        using var source = new FragmentedStream(Read("stage-boundaries.bin.xz"));
        using var output = new MemoryStream();
        var budget = new ArchiveOperationBudget();

        XzReadResult result = XzArchive.Decompress(source, output, new ArchiveDecompressionOptions { OperationBudget = budget });

        Assert.Equal(expected, output.ToArray());
        Assert.Equal(expected.LongLength, result.Length);
        Assert.Equal(expected.LongLength, budget.Usage.SelectedBytes);
        Assert.Equal(expected.LongLength, budget.Usage.ExpandedBytes);
    }

    [Fact]
    public void ChargesFilterPassesToTheDecodeWorkLimit() {
        using var source = new MemoryStream(Read("three-bcj-lzma2.xz"), writable: false);
        using var output = new MemoryStream();
        // 4 KiB for the Stream, 68 KiB for the LZMA2 decoder and 32 bytes for one raw 16-byte LZMA2 chunk.
        // The three CPU-filter passes are additional work.
        var options = new ArchiveDecompressionOptions { MaxDecompressionWorkBytes = 73760 };

        var error = Assert.Throws<OfficeInspectionResourceLimitException>(() => XzArchive.Decompress(source, output, options));

        Assert.Equal(nameof(ArchiveDecompressionOptions.MaxDecompressionWorkBytes), error.LimitName);
        Assert.Equal(0, output.Length);
    }

    [Theory]
    [InlineData("x86-wrong-property-size-1", "properties")]
    [InlineData("x86-wrong-property-size-5", "properties")]
    [InlineData("arm-misaligned", "aligned")]
    [InlineData("arm64-misaligned", "aligned")]
    [InlineData("x86-reversed-filter-order", "LZMA2 only as the last filter")]
    [InlineData("x86-bad-block-header-crc", "block header CRC32")]
    [InlineData("x86-check-of-prefilter-bytes", "Crc32 check")]
    [InlineData("x86-wrong-block-packed-size", "compressed block data")]
    [InlineData("x86-wrong-block-expanded-size", "uncompressed bytes")]
    [InlineData("x86-wrong-index-expanded", "index record")]
    public void RejectsMalformedFilteredBlocksAtTheAffectedStructure(string fixture, string expectedStructure) {
        using var source = new MemoryStream(Read(fixture + ".xz"), writable: false);

        var error = Assert.Throws<ArchiveCorruptionException>(() => XzArchive.Decompress(source, Stream.Null));

        Assert.Equal("xz", error.Format);
        Assert.Contains(expectedStructure, error.Expected);
        Assert.InRange(error.Offset ?? -1, 12, source.Length - 1);
    }

    [Theory]
    [InlineData("ppc")]
    [InlineData("ia64")]
    [InlineData("armt")]
    [InlineData("sparc")]
    [InlineData("riscv")]
    public void RestartsAlignedOffsetsAtEachBlockAcrossAddressWrap(string stem) {
        string directory = Path.Combine(AppContext.BaseDirectory, "Fixtures", "IndependentSevenZipBranchFilters");
        byte[] block = File.ReadAllBytes(Path.Combine(directory, stem + ".bin"));
        using var source = File.OpenRead(Path.Combine(directory, stem + "-reset.xz"));
        using var output = new MemoryStream();

        XzArchive.Decompress(source, output);

        Assert.Equal(block.Concat(block).ToArray(), output.ToArray());
    }

    private static byte[] Read(string name) =>
        File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Fixtures", "IndependentXzLzip", "CpuFilters", name));

    private sealed class FragmentedStream : MemoryStream {
        internal FragmentedStream(byte[] source) : base(source, writable: false) { }
        public override int Read(byte[] buffer, int offset, int count) => base.Read(buffer, offset, Math.Min(count, 1));
    }
}
