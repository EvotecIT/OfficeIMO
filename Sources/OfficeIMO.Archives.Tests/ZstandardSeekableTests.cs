using System.Diagnostics;
using System.Text;
using OfficeIMO.Archives.Compression;

namespace OfficeIMO.Archives.Tests;

public sealed class ZstandardSeekableTests {
    private const int FrameSize = 64 * 1024;

    [Fact]
    public void SeekTableListsEveryFrameWithTheSameBytesForAnyThreadCount() {
        byte[] input = Input();
        byte[] output = Compress(input, threads: 1);
        Assert.Equal(output, Compress(input, threads: 4));

        List<(int Start, int Compressed, int Plain, uint Checksum)> frames = Table(output);
        Assert.Equal((input.Length + FrameSize - 1) / FrameSize, frames.Count);
        for (int index = 0; index < frames.Count; index++) {
            var (start, compressed, plain, checksum) = frames[index];
            byte[] content = input.Skip(index * FrameSize).Take(plain).ToArray();
            Assert.Equal(Math.Min(FrameSize, input.Length - index * FrameSize), plain);
            Assert.Equal((uint)XxHash64.Hash(content), checksum);
            // Every frame decodes on its own.
            Assert.Equal(content, Decompress(output.AsSpan(start, compressed).ToArray()));
        }
        Assert.Equal(input, Decompress(output));
    }

    [Fact]
    public void EmptyInputWritesOneEmptyFrameAndItsTable() {
        byte[] output = Compress(Array.Empty<byte>(), threads: 1);
        var frame = Assert.Single(Table(output));
        Assert.Equal(0, frame.Plain);
        Assert.Empty(Decompress(output));
        using var reader = ArchiveReader.Open(new MemoryStream(output));
        Assert.Equal(0, Assert.Single(reader.Entries).Length);
    }

    [Theory]
    [InlineData("text-frames4096-level3.zst", "text.txt")]
    [InlineData("text-frames100000-level19.zst", "text.txt")]
    [InlineData("mixed-frames65536-level1.zst", "mixed.bin")]
    public void ReaderSeeksIntoReferenceSeekableFiles(string file, string inputName) {
        string root = Path.Combine(AppContext.BaseDirectory, "Fixtures", "IndependentZstandardSeekable");
        byte[] input = File.ReadAllBytes(Path.Combine(root, "inputs", inputName));
        using var reader = ArchiveReader.Open(new MemoryStream(File.ReadAllBytes(Path.Combine(root, file))));
        using Stream content = reader.OpenRead(0);
        Assert.True(content.CanSeek);
        Assert.Equal(input.Length, content.Length);
        foreach (int position in new[] { input.Length - 10, 0, 4090, 99990, input.Length / 2 }) {
            content.Position = position;
            Assert.Equal(input.Skip(position).Take(20).ToArray(), ReadUpTo(content, 20));
        }
        content.Position = 0;
        Assert.Equal(input, ReadUpTo(content, input.Length + 1));
    }

    [Fact]
    public void ReaderDecodesOnlyTheFramesItReads() {
        byte[] input = Input();
        byte[] output = Compress(input, threads: 1);
        var frames = Table(output);
        // Damage the middle of the third frame; the table still describes it.
        output[frames[2].Start + frames[2].Compressed / 2] ^= 0x5A;

        using var reader = ArchiveReader.Open(new MemoryStream(output));
        using Stream content = reader.OpenRead(0);
        content.Position = 4L * FrameSize + 100;
        Assert.Equal(input.Skip(4 * FrameSize + 100).Take(1000).ToArray(), ReadUpTo(content, 1000));
        content.Position = 2L * FrameSize;
        var error = Assert.Throws<ArchiveCorruptionException>(() => ReadUpTo(content, 10));
        Assert.InRange(error.Offset!.Value, frames[2].Start, frames[3].Start - 1);
    }

    [Fact]
    public void TableChecksumThatDiffersFromTheFrameFailsTheRead() {
        byte[] input = Input();
        byte[] output = Compress(input, threads: 1);
        // Entries follow the 8-byte skippable frame header; the checksum is the third field of entry 3.
        int table = TableStart(output);
        output[table + 8 + 3 * 12 + 8] ^= 1;

        using var reader = ArchiveReader.Open(new MemoryStream(output));
        using Stream content = reader.OpenRead(0);
        content.Position = FrameSize;
        Assert.Equal(input.Skip(FrameSize).Take(100).ToArray(), ReadUpTo(content, 100));
        content.Position = 3L * FrameSize;
        Assert.Throws<ArchiveCorruptionException>(() => ReadUpTo(content, 100));
    }

    [Fact]
    public void StreamsOpenedOnOneFileShareTheReadersDecodeWorkLimit() {
        byte[] input = Input();
        byte[] output = Compress(input, threads: 1);
        long opened, full;
        using (var reader = ArchiveReader.Open(new MemoryStream(output))) {
            opened = reader.DecompressionWorkBytes;
            using (Stream content = reader.OpenRead(0)) ReadUpTo(content, input.Length + 1);
            full = reader.DecompressionWorkBytes - opened;
        }

        // Room for one complete read and half of another: the second stream runs out partway through.
        using var limited = ArchiveReader.Open(new MemoryStream(output),
            new ArchiveReaderOptions { MaxDecompressionWorkBytes = opened + full + full / 2 });
        using (Stream first = limited.OpenRead(0)) Assert.Equal(input, ReadUpTo(first, input.Length + 1));
        using Stream second = limited.OpenRead(0);
        Assert.Throws<OfficeInspectionResourceLimitException>(() => ReadUpTo(second, input.Length + 1));
        Assert.InRange(limited.DecompressionWorkBytes, opened + full, opened + full + full / 2);
    }

    [Fact]
    public void FrameListedAsEmptyIsCheckedWhenTheContentIsReadToItsEnd() {
        byte[] output = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Fixtures", "IndependentZstandardSeekable",
            "text-frames4096-level3.zst"));
        // The last entry's decompressed size, 12 bytes before the 9-byte footer, now claims an empty frame.
        int entry = output.Length - 9 - 12;
        output[entry + 4] = output[entry + 5] = output[entry + 6] = output[entry + 7] = 0;

        using var reader = ArchiveReader.Open(new MemoryStream(output));
        Assert.Equal(ArchiveVerificationStatus.Invalid, Assert.Single(reader.Verify().Members).Status);
        using Stream content = reader.OpenRead(0);
        Assert.Throws<ArchiveCorruptionException>(() => ReadUpTo(content, (int)content.Length + 1));
    }

    [Fact]
    public void StreamWhoseTableDoesNotMatchItsFramesIsDecodedWhole() {
        byte[] input = Input();
        byte[] output = Compress(input, threads: 1);
        int table = TableStart(output);
        // The first frame's compressed size no longer reaches the second frame.
        output[table + 8]++;

        using var reader = ArchiveReader.Open(new MemoryStream(output));
        using Stream content = reader.OpenRead(0);
        Assert.IsNotType<ZstandardSeekableStream>(content);
        Assert.Equal(input, ReadUpTo(content, input.Length + 1));
    }

    [Fact]
    public void SeekableTarIsReadAsATar() {
        byte[] data = Input();
        using var tar = new MemoryStream();
        TestArchives.Write(ArchiveFormat.Tar, tar, [ArchiveWriteEntry.File("data.bin", data), ArchiveWriteEntry.File("b.txt", [66])]);
        using var reader = ArchiveReader.Open(new MemoryStream(Compress(tar.ToArray(), threads: 2)));
        Assert.Equal(new[] { "data.bin", "b.txt" }, reader.Entries.Select(entry => entry.Path));
        using Stream member = reader.OpenRead(0);
        Assert.Equal(data, ReadUpTo(member, data.Length + 1));
    }

    [Fact]
    public void FrameDecodedToClassifyASeekableTarCountsAsDecodeWork() {
        using var tar = new MemoryStream();
        TestArchives.Write(ArchiveFormat.Tar, tar, [ArchiveWriteEntry.File("data.bin", Input())]);
        byte[] output = Compress(tar.ToArray(), threads: 1);
        byte[] withoutTable = output.AsSpan(0, TableStart(output)).ToArray();
        long plain, seekable;
        using (var reader = ArchiveReader.Open(new MemoryStream(withoutTable))) plain = reader.DecompressionWorkBytes;
        using (var reader = ArchiveReader.Open(new MemoryStream(output))) seekable = reader.DecompressionWorkBytes;

        // The first frame is decoded to tell a TAR from a single file, then the whole stream is decoded again.
        Assert.True(seekable >= plain + FrameSize, $"{seekable} < {plain} + {FrameSize}");
        Assert.Throws<OfficeInspectionResourceLimitException>(() => ArchiveReader.Open(new MemoryStream(output),
            new ArchiveReaderOptions { MaxDecompressionWorkBytes = plain + FrameSize / 2 }));
    }

    [Fact]
    public void StreamsDecodingAtTheSameTimeCannotBothSpendTheSharedAllowance() {
        byte[] output = Compress(Input(), threads: 1);
        ZstandardSeekTable seekTable;
        using (var source = new MemoryStream(output)) seekTable = ZstandardSeekTable.TryRead(source, FrameSize, default)!;
        var measured = new ZstandardSeekableWork();
        using (var alone = new ZstandardSeekableStream(new MemoryStream(output), seekTable,
            ArchiveReader.CreateLimits(new ArchiveReaderOptions()), measured, ownsSource: true)) alone.ReadByte();

        // Room for one frame and a half; both streams start decoding their first frame before either finishes.
        ArchiveLimits limits = ArchiveReader.CreateLimits(new ArchiveReaderOptions { MaxDecompressionWorkBytes = measured.Total * 3 / 2 });
        var shared = new ZstandardSeekableWork();
        using var together = new Barrier(2);
        Exception?[] errors = new Exception?[2];
        Parallel.For(0, 2, index => {
            using var stream = new ZstandardSeekableStream(new RendezvousStream(output, together), seekTable, limits, shared,
                ownsSource: true);
            try { stream.ReadByte(); } catch (Exception error) { errors[index] = error; }
        });

        Assert.Single(errors, error => error is OfficeInspectionResourceLimitException);
        Assert.True(shared.Total <= measured.Total * 3 / 2, $"{shared.Total} > {measured.Total * 3 / 2}");
    }

    /// <summary>Waits on its first read until the other stream reaches its own, so both frame decodes overlap.</summary>
    private sealed class RendezvousStream(byte[] data, Barrier barrier) : MemoryStream(data, writable: false) {
        private bool _met;

        public override int Read(byte[] buffer, int offset, int count) {
            if (!_met) {
                _met = true;
                Assert.True(barrier.SignalAndWait(TimeSpan.FromSeconds(30)));
            }
            return base.Read(buffer, offset, count);
        }
    }

    [Fact]
    public void DecodeWorkStaysCountedAfterTheReaderIsDisposed() {
        byte[] input = Input();
        var reader = ArchiveReader.Open(new MemoryStream(Compress(input, threads: 1)));
        using (Stream content = reader.OpenRead(0)) ReadUpTo(content, input.Length + 1);
        long work = reader.DecompressionWorkBytes;
        reader.Dispose();
        Assert.Equal(work, reader.DecompressionWorkBytes);
    }

    [Fact]
    public void SingleSeekableFileIsHeldToMaxExpandedBytes() {
        byte[] output = Compress(Input(), threads: 1);
        Assert.Throws<OfficeInspectionResourceLimitException>(() => ArchiveReader.Open(new MemoryStream(output),
            new ArchiveReaderOptions { MaxEntryBytes = 1L << 30, MaxExpandedBytes = FrameSize }));
    }

    [Fact]
    public void FrameDecodedToClassifyASeekableFileCountsAsExpandedBytes() {
        var budget = new ArchiveOperationBudget(new ArchiveOperationLimits { MaxExpandedBytes = 0 });
        Assert.Throws<OfficeInspectionResourceLimitException>(() => ArchiveReader.Open(
            new MemoryStream(Compress(Input(), threads: 1)), new ArchiveReaderOptions { OperationBudget = budget }));
    }

    [Fact]
    public void EveryFrameDecodeCountsAsExpandedBytes() {
        byte[] input = Input();
        var budget = new ArchiveOperationBudget();
        using var reader = ArchiveReader.Open(new MemoryStream(Compress(input, threads: 1)),
            new ArchiveReaderOptions { OperationBudget = budget });
        long opened = budget.Usage.ExpandedBytes;
        using Stream content = reader.OpenRead(0);
        ReadUpTo(content, input.Length + 1);
        content.Position = 0;
        ReadUpTo(content, input.Length + 1);
        Assert.True(budget.Usage.ExpandedBytes - opened >= 2L * input.Length);
    }

    [Fact]
    public void OpeningASeekableFileReservesNoExpansionAheadOfItsFrames() {
        byte[] input = Input();
        var budget = new ArchiveOperationBudget();
        using var reader = ArchiveReader.Open(new MemoryStream(Compress(input, threads: 1)),
            new ArchiveReaderOptions { OperationBudget = budget });
        long opened = budget.Usage.ExpandedBytes;
        using (Stream content = reader.OpenRead(0)) Assert.Equal(0, budget.Usage.ExpandedBytes - opened);

        reader.ReserveTarSelection(reader.Entries, CancellationToken.None);
        Assert.Equal(0, budget.Usage.ExpandedBytes - opened);
    }

    [Fact]
    public void PlanAndBatchReportTheBytesAndWorkASeekableFileDecodes() {
        byte[] input = Input();
        using var reader = ArchiveReader.Open(new MemoryStream(Compress(input, threads: 1)));

        Assert.Equal(input.Length, reader.PlanRead(new[] { 0 }).DecodedBytes);
        foreach (ArchiveMemberStorage storage in new[] { ArchiveMemberStorage.Memory, ArchiveMemberStorage.TemporaryFile }) {
            long workBefore = reader.DecompressionWorkBytes;
            using ArchiveReadBatch batch = reader.ReadMembers(new[] { 0 }, input.Length, storage);
            Assert.Equal(input.Length, batch.DecodedBytes);
            // The batch reports the frame work its read charged, not the planned lower bound.
            Assert.Equal(reader.DecompressionWorkBytes - workBefore, batch.DecompressionWorkBytes);
        }
    }

    [Theory]
    [InlineData(true, ArchiveIntegrityChecks.Structure | ArchiveIntegrityChecks.Checksum)]
    [InlineData(false, ArchiveIntegrityChecks.Structure)]
    public void VerifyReportsFrameChecksumsWhenTheTableHasNone(bool frameChecksums, ArchiveIntegrityChecks expected) {
        byte[] input = Input();
        using var reader = ArchiveReader.Open(new MemoryStream(WithoutTableChecksums(Compress(input, threads: 1), frameChecksums)));

        ArchiveMemberVerification member = Assert.Single(reader.Verify().Members);
        Assert.Equal(ArchiveVerificationStatus.Verified, member.Status);
        Assert.Equal(expected, member.IntegrityChecks);
    }

    [Fact]
    public void EachStreamOnASharedAllowanceCountsItsOwnWork() {
        byte[] output = Compress(Input(), threads: 1);
        var source = new MemoryStream(output);
        var limits = ArchiveReader.CreateLimits(new ArchiveReaderOptions());
        ZstandardSeekTable table = ZstandardSeekTable.TryRead(source, limits.Window, CancellationToken.None)!;
        var shared = new ZstandardSeekableWork();
        using var batch = new ZstandardSeekableStream(source, table, limits, shared, ownsSource: false);
        using var lazy = new ZstandardSeekableStream(source, table, limits, shared, ownsSource: false);

        batch.ReadByte();
        long first = batch.ChargedWork;
        Assert.Equal(shared.Total, first);
        lazy.CopyTo(Stream.Null);
        Assert.Equal(first, batch.ChargedWork);
        Assert.Equal(shared.Total - first, lazy.ChargedWork);
    }

    [Fact]
    public void TableListingAFrameTooLargeForMemoryIsDecodedWhole() {
        byte[] input = Input();
        byte[] output = Compress(input, threads: 1);
        // The first entry's decompressed size now claims 2 GiB, which no frame buffer can hold.
        int entry = TableStart(output) + 8;
        BitConverter.GetBytes(0x80000000u).CopyTo(output, entry + 4);

        using var reader = ArchiveReader.Open(new MemoryStream(output),
            new ArchiveReaderOptions { MaxWindowBytes = 4L * 1024 * 1024 * 1024 });
        using Stream content = reader.OpenRead(0);
        Assert.IsNotType<ZstandardSeekableStream>(content);
        Assert.Equal(input, ReadUpTo(content, input.Length + 1));
    }

    [Fact]
    public void FrameLargerThanItsEntryReportsTheFrameOffset() {
        byte[] output = Compress(Input(), threads: 1);
        var frames = Table(output);
        // The second entry lists one byte fewer than the frame holds.
        int entry = TableStart(output) + 8 + 12;
        BitConverter.GetBytes(frames[1].Plain - 1).CopyTo(output, entry + 4);

        using var reader = ArchiveReader.Open(new MemoryStream(output));
        using Stream content = reader.OpenRead(0);
        content.Position = FrameSize + 10;
        var error = Assert.Throws<ArchiveCorruptionException>(() => ReadUpTo(content, 10));
        Assert.Equal(frames[1].Start, error.Offset);
    }

    [Fact]
    public void SeekTableNeedsZstandardAndAPartSize() {
        using var output = new MemoryStream();
        Assert.Throws<ArgumentException>(() => ArchiveCodec.CreateCompressionStream(output, ArchiveCompression.Zstandard,
            new() { ZstandardSeekTable = true }));
        Assert.Throws<ArgumentException>(() => ArchiveCodec.Compress(new MemoryStream(), output, ArchiveCompression.Xz,
            new() { ZstandardSeekTable = true, PartSize = FrameSize }));
    }

#if NET5_0_OR_GREATER
    [SeekableToolFact]
    public void ReferenceDecompressorReadsRangesThroughOurSeekTable() {
        string tool = Environment.GetEnvironmentVariable("OFFICEIMO_ZSTD_SEEKABLE_DECOMPRESSION")!;
        byte[] input = Input();
        using var fixture = new ArchiveFixtures();
        string path = Path.Combine(fixture.Root, "seekable.zst");
        File.WriteAllBytes(path, Compress(input, threads: 4));
        foreach (var (start, end) in new[] { (0, 10), (FrameSize - 5, FrameSize + 5), (3 * FrameSize + 7, input.Length) }) {
            byte[] range = Run(tool, path, start.ToString(), end.ToString());
            Assert.Equal(input.Skip(start).Take(end - start).ToArray(), range);
        }
    }

    private static byte[] Run(string tool, params string[] arguments) {
        var start = new ProcessStartInfo(tool) { RedirectStandardOutput = true, RedirectStandardError = true, UseShellExecute = false };
        foreach (string argument in arguments) start.ArgumentList.Add(argument);
        using Process process = Process.Start(start)!;
        using var output = new MemoryStream();
        Task copy = process.StandardOutput.BaseStream.CopyToAsync(output);
        string error = process.StandardError.ReadToEnd();
        copy.Wait();
        process.WaitForExit();
        Assert.True(process.ExitCode == 0, tool + " failed (" + process.ExitCode + "): " + error);
        return output.ToArray();
    }

    private sealed class SeekableToolFactAttribute : FactAttribute {
        public SeekableToolFactAttribute() {
            if (string.IsNullOrEmpty(Environment.GetEnvironmentVariable("OFFICEIMO_ZSTD_SEEKABLE_DECOMPRESSION")))
                Skip = "Set OFFICEIMO_ZSTD_SEEKABLE_DECOMPRESSION to the reference seekable_decompression example to check ranges with it.";
        }
    }
#endif

    /// <summary>The same frames under a seek table without entry checksums, optionally without their content checksums.</summary>
    private static byte[] WithoutTableChecksums(byte[] output, bool frameChecksums) {
        var rebuilt = new MemoryStream();
        var entries = new MemoryStream();
        var frames = Table(output);
        foreach (var (start, compressed, plain, _) in frames) {
            byte[] frame = output.Skip(start).Take(frameChecksums ? compressed : compressed - 4).ToArray();
            if (!frameChecksums) frame[4] &= 0xFB;
            rebuilt.Write(frame, 0, frame.Length);
            entries.Write(BitConverter.GetBytes(frame.Length), 0, 4);
            entries.Write(BitConverter.GetBytes(plain), 0, 4);
        }
        byte[] tail = BitConverter.GetBytes(0x184D2A5Eu).Concat(BitConverter.GetBytes((int)entries.Length + 9)).Concat(entries.ToArray())
            .Concat(BitConverter.GetBytes(frames.Count)).Append((byte)0).Concat(BitConverter.GetBytes(0x8F92EAB1u)).ToArray();
        rebuilt.Write(tail, 0, tail.Length);
        return rebuilt.ToArray();
    }

    private static byte[] Compress(byte[] input, int threads) {
        using var output = new MemoryStream();
        ArchiveCodec.Compress(new MemoryStream(input, writable: false), output, ArchiveCompression.Zstandard,
            new() { PartSize = FrameSize, MaxDegreeOfParallelism = threads, ZstandardSeekTable = true });
        return output.ToArray();
    }

    private static byte[] Decompress(byte[] input) {
        using var output = new MemoryStream();
        ArchiveCodec.Decompress(new MemoryStream(input), output, new() { Method = ArchiveCompression.Zstandard });
        return output.ToArray();
    }

    /// <summary>Reads the seek table by the published layout: entries of compressed size, decompressed size and checksum,
    /// then the frame count, the descriptor and the seekable magic number.</summary>
    private static List<(int Start, int Compressed, int Plain, uint Checksum)> Table(byte[] output) {
        int n = output.Length;
        Assert.Equal(0x8F92EAB1u, BitConverter.ToUInt32(output, n - 4));
        Assert.Equal(0x80, output[n - 5]);
        int count = BitConverter.ToInt32(output, n - 9);
        int table = n - 9 - count * 12 - 8;
        Assert.Equal(0x184D2A5Eu, BitConverter.ToUInt32(output, table));
        Assert.Equal(count * 12 + 9, BitConverter.ToInt32(output, table + 4));
        var frames = new List<(int, int, int, uint)>();
        int start = 0;
        for (int index = 0; index < count; index++) {
            int entry = table + 8 + index * 12;
            int compressed = BitConverter.ToInt32(output, entry);
            frames.Add((start, compressed, BitConverter.ToInt32(output, entry + 4), BitConverter.ToUInt32(output, entry + 8)));
            start += compressed;
        }
        Assert.Equal(table, start);
        return frames;
    }

    private static int TableStart(byte[] output) {
        var frames = Table(output);
        return frames[frames.Count - 1].Start + frames[frames.Count - 1].Compressed;
    }

    private static byte[] ReadUpTo(Stream stream, int count) {
        var buffer = new byte[count];
        int total = 0, read;
        while (total < count && (read = stream.Read(buffer, total, count - total)) > 0) total += read;
        return buffer.AsSpan(0, total).ToArray();
    }

    /// <summary>Five and a half frames of text whose phrases recur across frame boundaries.</summary>
    private static byte[] Input() {
        var text = new StringBuilder();
        for (int line = 0; text.Length < FrameSize * 11 / 2; line++)
            text.Append("Line ").Append(line).Append(" of the tide table: harbour ").Append(line % 23).Append(", depth ")
                .Append(line % 7).Append(" metres.\n");
        return Encoding.ASCII.GetBytes(text.ToString(0, FrameSize * 11 / 2));
    }
}
