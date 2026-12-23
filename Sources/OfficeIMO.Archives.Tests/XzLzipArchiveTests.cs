using OfficeIMO.Archives.SevenZip;
using OfficeIMO.Archives.Compression;

namespace OfficeIMO.Archives.Tests;

public sealed class XzLzipArchiveTests {
    [Theory]
    [InlineData("text-preset0.xz", "text.txt", XzCheck.Crc64, 1)]
    [InlineData("text-preset6-crc64.xz", "text.txt", XzCheck.Crc64, 1)]
    [InlineData("text-single-thread.xz", "text.txt", XzCheck.Crc64, 1)]
    [InlineData("text-crc32.xz", "text.txt", XzCheck.Crc32, 1)]
    [InlineData("text-sha256.xz", "text.txt", XzCheck.Sha256, 1)]
    [InlineData("text-nocheck.xz", "text.txt", XzCheck.None, 1)]
    [InlineData("mixed-preset9e.xz", "mixed.bin", XzCheck.Crc64, 1)]
    [InlineData("mixed-blocks.xz", "mixed.bin", XzCheck.Crc64, 6)]
    [InlineData("mixed-threads.xz", "mixed.bin", XzCheck.Crc64, 3)]
    [InlineData("samples-delta.xz", "samples.bin", XzCheck.Crc64, 1)]
    [InlineData("samples-delta2.xz", "samples.bin", XzCheck.Crc64, 1)]
    [InlineData("text-x86.xz", "text.txt", XzCheck.Crc64, 1)]
    [InlineData("text-dict4k.xz", "text.txt", XzCheck.Crc64, 1)]
    [InlineData("empty.xz", "empty.bin", XzCheck.Crc64, 0)]
    public void DecodesXzFilesWrittenByXzUtils(string fixture, string input, XzCheck check, int blocks) {
        byte[] expected = ReadInput(input);
        var budget = new ArchiveOperationBudget();
        var output = new MemoryStream();

        XzReadResult result = XzArchive.Decompress(Open(fixture), output, new ArchiveDecompressionOptions { OperationBudget = budget });

        Assert.Equal(expected, output.ToArray());
        Assert.Equal(check, result.Check);
        Assert.Equal(blocks, result.BlockCount);
        Assert.Equal(1, result.StreamCount);
        Assert.Equal(expected.LongLength, budget.Usage.SelectedBytes);
    }

    [Fact]
    public void ConcatenatedXzStreamsWithPaddingFormOneStream() {
        var output = new MemoryStream();
        XzReadResult result = XzArchive.Decompress(Open("concatenated.xz"), output);
        Assert.Equal(ReadInput("text.txt").Concat(ReadInput("mixed.bin")).ToArray(), output.ToArray());
        Assert.Equal(2, result.StreamCount);
    }

    [Fact]
    public void DictionariesAboveTheWindowLimitAreRefusedBeforeDecoding() {
        OfficeLimitExceededException error = Assert.Throws<OfficeLimitExceededException>(() =>
            XzArchive.Decompress(Open("text-dict128m.xz"), new MemoryStream()));
        Assert.Equal(nameof(ArchiveDecompressionOptions.MaxWindowBytes), error.LimitName);

        var output = new MemoryStream();
        XzArchive.Decompress(Open("text-dict128m.xz"), output, new ArchiveDecompressionOptions { MaxWindowBytes = 128L * 1024 * 1024 });
        Assert.Equal(ReadInput("text.txt"), output.ToArray());
    }

    [Theory]
    [InlineData("text-level0.lz", "text.txt")]
    [InlineData("text-level6.lz", "text.txt")]
    [InlineData("mixed-level9.lz", "mixed.bin")]
    [InlineData("text-dict4k.lz", "text.txt")]
    [InlineData("empty.lz", "empty.bin")]
    public void DecodesLzipFilesWrittenByLzip(string fixture, string input) {
        byte[] expected = ReadInput(input);
        var output = new MemoryStream();
        LzipReadResult result = LzipArchive.Decompress(Open(fixture), output);
        Assert.Equal(expected, output.ToArray());
        Assert.Equal(1, result.MemberCount);
    }

    [Fact]
    public void ConcatenatedLzipMembersFormOneStream() {
        var output = new MemoryStream();
        LzipReadResult result = LzipArchive.Decompress(Open("concatenated.lz"), output);
        Assert.Equal(ReadInput("text.txt").Concat(ReadInput("mixed.bin")).ToArray(), output.ToArray());
        Assert.Equal(2, result.MemberCount);
    }

    [Theory]
    [InlineData("text-preset6-crc64.xz")]
    [InlineData("text-level6.lz")]
    public void OutputBeyondTheEntryLimitIsRefused(string fixture) {
        var options = new ArchiveDecompressionOptions { MaxEntryBytes = 64 * 1024 };
        OfficeLimitExceededException error = Assert.Throws<OfficeLimitExceededException>(() => Decompress(fixture, options));
        Assert.Equal(nameof(ArchiveDecompressionOptions.MaxEntryBytes), error.LimitName);
    }

    [Theory]
    [InlineData("mixed-blocks.xz", "xz")]
    [InlineData("text-sha256.xz", "xz")]
    [InlineData("samples-delta.xz", "xz")]
    [InlineData("text-dict4k.xz", "xz")]
    [InlineData("text-level6.lz", "lzip")]
    [InlineData("text-dict4k.lz", "lzip")]
    public void EveryTruncationFailsWithATypedErrorInsideTheInput(string fixture, string format) {
        byte[] source = ReadFixture(fixture);
        foreach (int length in TruncationLengths(source.Length)) {
            OfficeInvalidFileException error = Assert.Throws<OfficeInvalidFileException>(() =>
                Decompress(fixture, null, new MemoryStream(source, 0, length, writable: false)));
            Assert.InRange(error.Offset ?? -1, 0, length);
            Assert.Contains(format, error.Message, StringComparison.OrdinalIgnoreCase);
        }
    }

    /// <summary>Every length for fixtures up to 8 KiB. Larger ones would decode quadratically, so they get every length
    /// through the headers and the first blocks, every length through the last blocks, the index and the footer, and
    /// every 11th length between.</summary>
    private static IEnumerable<int> TruncationLengths(int size) {
        for (int length = 0; length < size; length++)
            if (size <= 8192 || length < 1024 || length >= size - 1024 || length % 11 == 0) yield return length;
    }

    [Theory]
    [InlineData("mixed-blocks.xz", "mixed.bin")]
    [InlineData("text-sha256.xz", "text.txt")]
    [InlineData("samples-delta.xz", "samples.bin")]
    [InlineData("text-level6.lz", "text.txt")]
    [InlineData("text-dict4k.lz", "text.txt")]
    [InlineData("text-dict4k.xz", "text.txt")]
    public void FlippedBitsFailWithTypedErrorsOnly(string fixture, string input) {
        byte[] original = ReadFixture(fixture);
        byte[] expected = ReadInput(input);
        var random = new Random(11);
        var options = new ArchiveDecompressionOptions { MaxEntryBytes = 1024 * 1024, MaxWindowBytes = 16L * 1024 * 1024 };
        for (int trial = 0; trial < 400; trial++) {
            byte[] damaged = (byte[])original.Clone();
            int position = trial < 48 ? trial : random.Next(damaged.Length);
            damaged[position] ^= (byte)(1 << random.Next(8));
            var output = new MemoryStream();
            Exception? error = Record.Exception(() => Decompress(fixture, options, new MemoryStream(damaged, writable: false), output));
            // Every damaged byte is covered by a CRC or the block check; bits a decoder ignores must leave the output intact.
            if (error == null) {
                Assert.Equal(expected, output.ToArray());
                continue;
            }
            Assert.True(error is OfficeInvalidFileException or OfficeLimitExceededException,
                $"Flipping a bit at byte {position} raised {error.GetType().Name}: {error.Message}");
            if (error is OfficeInvalidFileException corruption) Assert.InRange(corruption.Offset ?? -1, 0, damaged.Length);
        }
    }

    [Fact]
    public void TrailingDataAfterTheLastLzipMemberIsRejectedAtItsOffset() {
        byte[] member = ReadFixture("text-level0.lz");
        byte[] source = member.Concat(new byte[] { 0, 0, 0, 0 }).ToArray();
        OfficeInvalidFileException error = Assert.Throws<OfficeInvalidFileException>(() =>
            LzipArchive.Decompress(new MemoryStream(source), new MemoryStream()));
        Assert.Equal(member.Length, error.Offset);
    }

    [Fact]
    public void XzStreamPaddingMustComeInFourByteUnits() {
        byte[] stream = ReadFixture("text-preset0.xz");
        byte[] source = stream.Concat(new byte[] { 0, 0 }).ToArray();
        OfficeInvalidFileException error = Assert.Throws<OfficeInvalidFileException>(() =>
            XzArchive.Decompress(new MemoryStream(source), new MemoryStream()));
        Assert.Equal(stream.Length, error.Offset);
    }

    [Fact]
    public void EmptyXzBlocksAreChargedAsDecodeWork() {
        // Blocks that hold only the LZMA2 end marker produce nothing, but each still creates a decoder.
        byte[] source = EmptyBlocksStream(100);

        var output = new MemoryStream();
        XzReadResult result = XzArchive.Decompress(new MemoryStream(source), output);
        Assert.Equal(100, result.BlockCount);
        Assert.Equal(0, output.Length);

        OfficeLimitExceededException error = Assert.Throws<OfficeLimitExceededException>(() =>
            XzArchive.Decompress(new MemoryStream(source), new MemoryStream(), new ArchiveDecompressionOptions { MaxDecompressionWorkBytes = 1024 * 1024 }));
        Assert.Equal(nameof(ArchiveDecompressionOptions.MaxDecompressionWorkBytes), error.LimitName);
    }

    [Fact]
    public void EmptyXzStreamsAreChargedAsDecodeWork() {
        byte[] empty = ReadFixture("empty.xz");
        byte[] source = Enumerable.Repeat(empty, 1000).SelectMany(stream => stream).ToArray();

        Assert.Equal(1000, XzArchive.Decompress(new MemoryStream(source), new MemoryStream()).StreamCount);
        OfficeLimitExceededException error = Assert.Throws<OfficeLimitExceededException>(() =>
            XzArchive.Decompress(new MemoryStream(source), new MemoryStream(), new ArchiveDecompressionOptions { MaxDecompressionWorkBytes = 1024 * 1024 }));
        Assert.Equal(nameof(ArchiveDecompressionOptions.MaxDecompressionWorkBytes), error.LimitName);
    }

    [Fact]
    public void CancellationOnTheLastCompressedReadPublishesNothing() {
        // The block's compressed data ends at byte 6,868; the decoder holds all output until the end marker.
        byte[] source = ReadFixture("text-preset6-crc64.xz");
        using var cancellation = new CancellationTokenSource();
        var budget = new ArchiveOperationBudget();
        var output = new MemoryStream();

        Assert.ThrowsAny<OperationCanceledException>(() => XzArchive.Decompress(new CancelAtStream(source, 6868, cancellation), output,
            new ArchiveDecompressionOptions { OperationBudget = budget }, cancellation.Token));

        Assert.Equal(0, output.Length);
        Assert.Equal(0, budget.Usage.SelectedBytes);
    }

    [Fact]
    public void XzSourceThatShrinksBetweenStreamsIsCorrupt() {
        byte[] stream = ReadFixture("text-preset0.xz");
        var source = new MemoryStream();
        source.Write(stream, 0, stream.Length);
        source.Write(stream, 0, stream.Length);
        source.Position = 0;

        // The first block's output arrives before its index, so the second stream is gone before the decoder reaches it.
        OfficeInvalidFileException error = Assert.Throws<OfficeInvalidFileException>(() =>
            XzArchive.Decompress(source, new TruncatingStream(source, stream.Length)));
        Assert.Equal(stream.Length, error.Offset);
    }

    [Fact]
    public void XzStreamPaddingIsChargedAsDecodeWork() {
        byte[] source = ReadFixture("text-preset0.xz").Concat(new byte[4 * 1024 * 1024]).ToArray();
        var options = new ArchiveDecompressionOptions { MaxDecompressionWorkBytes = 1024 * 1024 };

        OfficeLimitExceededException error = Assert.Throws<OfficeLimitExceededException>(() =>
            XzArchive.Decompress(new MemoryStream(source), new MemoryStream(), options));
        Assert.Equal(nameof(ArchiveDecompressionOptions.MaxDecompressionWorkBytes), error.LimitName);
    }

    [Theory]
    [InlineData("text-level0.lz", 6)]
    [InlineData("text-preset0.xz", 13)]
    public void CancellationWithTheLastHeaderByteChargesNoDecoderSetup(string fixture, long headerEnd) {
        using var cancellation = new CancellationTokenSource();
        var budget = new ArchiveOperationBudget();

        Assert.ThrowsAny<OperationCanceledException>(() => Decompress(fixture, new ArchiveDecompressionOptions { OperationBudget = budget },
            new CancelAtStream(ReadFixture(fixture), headerEnd, cancellation), cancellationToken: cancellation.Token));

        Assert.InRange(budget.Usage.DecompressionWorkBytes, 0, LzmaFolderDecoder.StreamingSetupWork - 1);
        Assert.Equal(0, budget.Usage.ExpandedBytes);
    }

    [Theory]
    [InlineData("text-level6.lz")]
    [InlineData("text-single-thread.xz")]
    public void TheOutputLimitStopsDecodingBeforeExpansionIsCharged(string fixture) {
        var budget = new ArchiveOperationBudget();

        OfficeLimitExceededException error = Assert.Throws<OfficeLimitExceededException>(() =>
            Decompress(fixture, new ArchiveDecompressionOptions { MaxExpandedBytes = 1, OperationBudget = budget }));

        Assert.Equal(nameof(ArchiveDecompressionOptions.MaxExpandedBytes), error.LimitName);
        Assert.InRange(budget.Usage.ExpandedBytes, 0, 1);
    }

    [Fact]
    public void CancellationWithAChunkHeaderWinsOverTheOutputLimit() {
        // Single-threaded xz omits the block sizes, so the output limit is first checked at the chunk header.
        byte[] source = ReadFixture("text-single-thread.xz");
        // The first LZMA2 chunk header follows the 12-byte stream header and the block header; its packed size ends 5
        // bytes in, before the property byte.
        long chunkSizesEnd = 12 + (source[12] + 1) * 4 + 5;
        using var cancellation = new CancellationTokenSource();

        Assert.ThrowsAny<OperationCanceledException>(() => XzArchive.Decompress(new CancelAtStream(source, chunkSizesEnd, cancellation),
            new MemoryStream(), new ArchiveDecompressionOptions { MaxExpandedBytes = 1 }, cancellation.Token));
    }

    [Fact]
    public void XzPaddingWorkDoesNotDependOnReadSize() {
        byte[] source = ReadFixture("empty.xz").Concat(new byte[128]).ToArray();
        var whole = new ArchiveOperationBudget();
        var trickled = new ArchiveOperationBudget();

        XzArchive.Decompress(new MemoryStream(source), new MemoryStream(), new ArchiveDecompressionOptions { OperationBudget = whole });
        XzArchive.Decompress(new OneByteStream(source), new MemoryStream(), new ArchiveDecompressionOptions { OperationBudget = trickled });

        Assert.Equal(whole.Usage.DecompressionWorkBytes, trickled.Usage.DecompressionWorkBytes);
    }

    [Fact]
    public void ExpansionDecodedBeforeTheLzipOutputLimitStaysCharged() {
        var budget = new ArchiveOperationBudget();

        Assert.Throws<OfficeLimitExceededException>(() =>
            Decompress("text-level6.lz", new ArchiveDecompressionOptions { MaxExpandedBytes = 4097, OperationBudget = budget }));

        // Everything decoded up to the symbol that would pass the limit is charged; that symbol is at most one match.
        Assert.InRange(budget.Usage.ExpandedBytes, 4097 - 273, 4097);
    }

    [Fact]
    public void LzipChargesEachAdmittedSymbolBeforeTheSharedLimitRejectsTheNext() {
        var budget = new ArchiveOperationBudget(new ArchiveOperationLimits { MaxExpandedBytes = 7 });
        var options = new ArchiveDecompressionOptions { OperationBudget = budget };

        for (int attempt = 0; attempt < 2; attempt++) {
            var error = Assert.Throws<OfficeLimitExceededException>(() => Decompress("text-level0.lz", options));
            Assert.Equal("Operation.MaxExpandedBytes", error.LimitName);
            Assert.InRange(budget.Usage.ExpandedBytes, 1, 7);
        }
    }

    [Theory]
    [InlineData("text-level0.lz", 3)]
    [InlineData("text-preset0.xz", 6)]
    public void AReadThatCancelsAndEndsIsCancellation(string fixture, int length) {
        // The source ends inside the header, and the read that finds the end is the one that cancels.
        using var cancellation = new CancellationTokenSource();
        byte[] source = ReadFixture(fixture).Take(length).ToArray();

        Assert.ThrowsAny<OperationCanceledException>(() => Decompress(fixture, null, new CancelAtStream(source, length, cancellation),
            cancellationToken: cancellation.Token));
    }

    [Fact]
    public void HistoryGrowthStopsAtTheArrayLimitInsteadOfRejectingTheBlock() {
        long limit = LzmaFolderDecoder.MaxHistoryBytes;
        // A full 1 GiB buffer for a 3 GiB dictionary needs only a little more; growing it as usual would pass the array limit.
        Assert.Equal(limit, LzmaFolderDecoder.GrowthTarget(1 << 30, (1L << 30) + 4096, 3u << 30));
        Assert.Equal(4L << 20, LzmaFolderDecoder.GrowthTarget(1 << 20, (1L << 20) + 1, 64u << 20));
        // Known output needs no room past its end.
        Assert.Equal(3L << 20, LzmaFolderDecoder.GrowthTarget(1 << 20, (1L << 20) + 1, 64u << 20, 3L << 20));
        Assert.Throws<NotSupportedException>(() => LzmaFolderDecoder.GrowthTarget(1 << 30, limit + 1, 3u << 30));
    }

    [Fact]
    public void CancellationStopsALongStreamPaddingScan() {
        byte[] stream = ReadFixture("text-preset0.xz");
        byte[] source = stream.Concat(new byte[1024 * 1024]).ToArray();
        using var cancellation = new CancellationTokenSource();
        var input = new CancelAtStream(source, stream.Length + 4096, cancellation);

        Assert.ThrowsAny<OperationCanceledException>(() =>
            XzArchive.Decompress(input, new MemoryStream(), cancellationToken: cancellation.Token));
        Assert.True(input.Position < source.Length, "The padding scan read the whole suffix after cancellation.");
    }

    [Theory]
    [InlineData("text-preset0.xz")]
    [InlineData("text-level0.lz")]
    public void DecodingStartsAtTheSourcePositionAndEndsAtItsEnd(string fixture) {
        byte[] prefix = { 1, 2, 3 };
        var source = new MemoryStream(prefix.Concat(ReadFixture(fixture)).ToArray(), writable: false) { Position = prefix.Length };
        var output = new MemoryStream();

        Decompress(fixture, null, source, output);

        Assert.Equal(ReadInput("text.txt"), output.ToArray());
        Assert.Equal(source.Length, source.Position);
    }

    [Fact]
    public void UnusableDestinationsAreRejectedBeforeInputIsCharged() {
        var budget = new ArchiveOperationBudget();
        Assert.Throws<ArgumentException>(() => XzArchive.Decompress(Open("text-preset0.xz"), new MemoryStream(new byte[16], writable: false),
            new ArchiveDecompressionOptions { OperationBudget = budget }));
        Stream same = Open("text-level0.lz");
        Assert.Throws<ArgumentException>(() => LzipArchive.Decompress(same, same, new ArchiveDecompressionOptions { OperationBudget = budget }));
        Assert.Equal(0, budget.Usage.InputBytes);
    }

    [Fact]
    public void Crc64MatchesTheXzCheckValue() {
        // The CHECK value from the xz format specification: CRC-64 of the nine ASCII digits "123456789".
        byte[] digits = Encoding.ASCII.GetBytes("123456789");
        Assert.Equal(0x995DC9BBDF1939FAUL, Crc64.Compute(digits, 0, digits.Length));
    }

    [Theory]
    [InlineData("text-sha256.xz")]
    [InlineData("samples-delta.xz")]
    [InlineData("text-level6.lz")]
    public void DestinationErrorsAreNotReportedAsCorruptInput(string fixture) {
        // The input is valid, so an InvalidDataException the destination raises is its own and reaches the caller as it was.
        var refused = new InvalidDataException("The destination refused the write.");
        InvalidDataException error = Assert.Throws<InvalidDataException>(() => Decompress(fixture, null, output: new RefusingStream(refused)));
        Assert.Same(refused, error);
    }

    private static object Decompress(string fixture, ArchiveDecompressionOptions? options, Stream? source = null, Stream? output = null,
        CancellationToken cancellationToken = default) {
        source ??= Open(fixture);
        output ??= new MemoryStream();
        return fixture.EndsWith(".xz", StringComparison.Ordinal)
            ? XzArchive.Decompress(source, output, options, cancellationToken)
            : LzipArchive.Decompress(source, output, options, cancellationToken);
    }

    private static Stream Open(string fixture) => new MemoryStream(ReadFixture(fixture), writable: false);

    private static byte[] ReadFixture(string name) =>
        File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Fixtures", "IndependentXzLzip", name));

    private static byte[] ReadInput(string name) =>
        File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Fixtures", "IndependentXzLzip", "inputs", name));

    /// <summary>An xz stream (no check) whose blocks each hold only the LZMA2 end marker.</summary>
    [Fact]
    public void SlidingHistoryCopiesAboutOnceThroughOutputLargerThanTheDictionary() {
        // 64 MiB through an 8 MiB dictionary. Uncompressed chunks charge twice their size; sliding and growing the
        // history must stay within about one more output and two dictionaries, as a valid xz -6 file of any size needs.
        const int dictionary = 8 * 1024 * 1024;
        const int output = 64 * 1024 * 1024;
        var options = new ArchiveDecompressionOptions {
            MaxEntryBytes = output,
            MaxExpandedBytes = output,
            MaxInputBytes = 2L * output,
            MaxDecompressionWorkBytes = 3L * output + 2L * dictionary
        };
        XzReadResult result = XzArchive.Decompress(new MemoryStream(UncompressedChunksStream(0x16, new byte[output]), writable: false), Stream.Null, options);
        Assert.Equal(output, result.Length);
    }

    /// <summary>One xz stream with no check and one LZMA2 block that stores <paramref name="content"/> in uncompressed chunks.</summary>
    internal static byte[] UncompressedChunksStream(byte dictionaryProperty, byte[] content) {
        int length = content.Length;
        const int chunk = 64 * 1024;
        var data = new List<byte>();
        byte[] flags = { 0x00, 0x00 };
        data.AddRange(new byte[] { 0xFD, 0x37, 0x7A, 0x58, 0x5A, 0x00 });
        data.AddRange(flags);
        data.AddRange(LittleEndian(Crc32(flags)));
        byte[] header = { 0x02, 0x00, 0x21, 0x01, dictionaryProperty, 0x00, 0x00, 0x00 };
        data.AddRange(header);
        data.AddRange(LittleEndian(Crc32(header)));
        int blockStart = data.Count;
        for (int written = 0; written < length; written += chunk) {
            int size = Math.Min(chunk, length - written);
            data.Add(written == 0 ? (byte)0x01 : (byte)0x02);
            data.Add((byte)((size - 1) >> 8));
            data.Add((byte)(size - 1));
            data.AddRange(new ArraySegment<byte>(content, written, size));
        }
        data.Add(0x00);
        long unpadded = 12 + data.Count - blockStart;
        while ((data.Count - blockStart) % 4 != 0) data.Add(0x00);
        var index = new List<byte> { 0x00 };
        index.AddRange(Varint(1));
        index.AddRange(Varint(unpadded));
        index.AddRange(Varint(length));
        while (index.Count % 4 != 0) index.Add(0x00);
        index.AddRange(LittleEndian(Crc32(index.ToArray())));
        data.AddRange(index);
        var footer = new List<byte>();
        footer.AddRange(LittleEndian((uint)(index.Count / 4 - 1)));
        footer.AddRange(flags);
        data.AddRange(LittleEndian(Crc32(footer.ToArray())));
        data.AddRange(footer);
        data.AddRange(new[] { (byte)'Y', (byte)'Z' });
        return data.ToArray();
    }

    private static byte[] EmptyBlocksStream(int blocks) {
        var data = new List<byte>();
        byte[] flags = { 0x00, 0x00 };
        data.AddRange(new byte[] { 0xFD, 0x37, 0x7A, 0x58, 0x5A, 0x00 });
        data.AddRange(flags);
        data.AddRange(LittleEndian(Crc32(flags)));
        // Header size byte 2 (12 bytes), one filter, LZMA2 with a 4 KiB dictionary, padding, CRC32.
        byte[] header = { 0x02, 0x00, 0x21, 0x01, 0x00, 0x00, 0x00, 0x00 };
        for (int block = 0; block < blocks; block++) {
            data.AddRange(header);
            data.AddRange(LittleEndian(Crc32(header)));
            // The end marker, then three bytes of block padding.
            data.AddRange(new byte[] { 0x00, 0x00, 0x00, 0x00 });
        }
        var index = new List<byte> { 0x00 };
        index.AddRange(Varint(blocks));
        for (int block = 0; block < blocks; block++) {
            index.AddRange(Varint(13));
            index.Add(0x00);
        }
        while (index.Count % 4 != 0) index.Add(0x00);
        index.AddRange(LittleEndian(Crc32(index.ToArray())));
        data.AddRange(index);
        var footer = new List<byte>();
        footer.AddRange(LittleEndian((uint)(index.Count / 4 - 1)));
        footer.AddRange(flags);
        data.AddRange(LittleEndian(Crc32(footer.ToArray())));
        data.AddRange(footer);
        data.AddRange(new[] { (byte)'Y', (byte)'Z' });
        return data.ToArray();
    }

    private static IEnumerable<byte> Varint(long value) {
        var bytes = new List<byte>();
        while (value >= 0x80) {
            bytes.Add((byte)(value | 0x80));
            value >>= 7;
        }
        bytes.Add((byte)value);
        return bytes;
    }

    private static byte[] LittleEndian(uint value) => new[] { (byte)value, (byte)(value >> 8), (byte)(value >> 16), (byte)(value >> 24) };

    private static uint Crc32(byte[] data) {
        uint crc = 0xFFFFFFFF;
        foreach (byte value in data) {
            crc ^= value;
            for (int bit = 0; bit < 8; bit++) crc = (crc & 1) != 0 ? (crc >> 1) ^ 0xEDB88320 : crc >> 1;
        }
        return ~crc;
    }

    /// <summary>Output that truncates the source once output arrives, as if the file shrank mid-read.</summary>
    private sealed class TruncatingStream : MemoryStream {
        private readonly MemoryStream _source;
        private readonly long _length;
        public TruncatingStream(MemoryStream source, long length) {
            _source = source;
            _length = length;
        }
        public override void Write(byte[] buffer, int offset, int count) {
            base.Write(buffer, offset, count);
            if (_source.Length > _length) _source.SetLength(_length);
        }
    }

    private sealed class RefusingStream : MemoryStream {
        private readonly Exception _error;
        public RefusingStream(Exception error) => _error = error;
        public override void Write(byte[] buffer, int offset, int count) => throw _error;
    }

    private sealed class OneByteStream : MemoryStream {
        public OneByteStream(byte[] data) : base(data, writable: false) { }
        public override int Read(byte[] buffer, int offset, int count) => base.Read(buffer, offset, Math.Min(count, 1));
    }

    private sealed class CancelAtStream : MemoryStream {
        private readonly long _cancelAt;
        private readonly CancellationTokenSource _cancellation;
        public CancelAtStream(byte[] data, long cancelAt, CancellationTokenSource cancellation) : base(data, writable: false) {
            _cancelAt = cancelAt;
            _cancellation = cancellation;
        }
        public override int Read(byte[] buffer, int offset, int count) {
            int read = base.Read(buffer, offset, count);
            if (Position >= _cancelAt) _cancellation.Cancel();
            return read;
        }
    }
}
