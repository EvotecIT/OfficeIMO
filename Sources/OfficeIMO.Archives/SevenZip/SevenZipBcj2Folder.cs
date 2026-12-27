using OfficeIMO.Archives.Compression;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Archives.SevenZip;

/// <summary>Checks and opens four independently bounded BCJ2 lanes, with private staging for upstream codecs.</summary>
internal sealed class SevenZipBcj2Folder {
    private readonly SevenZipBcj2Lane[] _lanes;
    internal long Offset { get; }
    internal long Size { get; }
    internal long PackedSize { get; }
    internal long TemporaryBytes { get; }
    internal long FilterWork { get; }
    internal long PackedChecksumWork { get; }

    internal SevenZipBcj2Folder(SevenZipBcj2Lane[] lanes, long size, long offset) {
        _lanes = lanes;
        Size = size;
        Offset = offset;

        long main = lanes[0].Size, call = lanes[1].Size, jump = lanes[2].Size;
        long service = lanes[Bcj2Decoder.ServiceLane].Size;
        if ((call & 3) != 0 || (jump & 3) != 0 || main > size ||
            call > size - main || jump != size - main - call)
            throw SevenZipInput.Invalid("The 7z BCJ2 data lanes do not cover the declared folder size in complete operands.");
        // The five-byte initializer and at most one normalization byte per main byte bound the side service.
        if (service < 5 || service - 5 > main)
            throw SevenZipInput.Invalid("The 7z BCJ2 service lane has an invalid length.");

        long work = SaturatingAdd(size, service);
        long packedSize = 0, temporary = 0, checksumWork = 0;
        foreach (SevenZipBcj2Lane lane in lanes) {
            packedSize += lane.Packed.Size;
            if (lane.Packed.Crc.HasValue) checksumWork += lane.Packed.Size;
            if (!lane.NeedsStaging) continue;
            // Each staged byte is written by its upstream decoder, then read by the BCJ2 scanner.
            work = SaturatingAdd(SaturatingAdd(work, lane.Size), lane.Size);
            if (lane.Size > ArchiveSpillStream.DefaultMemoryLimit) {
                temporary = SaturatingAdd(temporary, lane.Size);
                // Promotion to a temporary file can also replay the retained prefix.
                work = SaturatingAdd(work, ArchiveSpillStream.DefaultMemoryLimit);
            }
        }
        PackedSize = packedSize;
        TemporaryBytes = temporary;
        FilterWork = work;
        PackedChecksumWork = checksumWork;
    }

    internal bool HasPackedChecksums => _lanes.All(lane => lane.Packed.Size == 0 || lane.Packed.Crc.HasValue);

    internal static long SaturatingAdd(long left, long right) => left + Math.Min(right, long.MaxValue - left);

    internal void CheckResources(ArchiveBlockBudget budget, CancellationToken token) {
        token.ThrowIfCancellationRequested();
        ArchiveLimits.Check(TemporaryBytes, budget.MaximumTemporary, nameof(ArchiveReaderOptions.MaxTemporaryBytes));
        foreach (SevenZipBcj2Lane lane in _lanes) {
            if (lane.NeedsStaging)
                ArchiveLimits.Check(lane.Dictionary, budget.MaximumWindow, nameof(ArchiveDecompressionOptions.MaxWindowBytes));
        }
    }

    internal void Decode(Stream source, LzmaOutputSink sink, ArchiveBlockBudget budget, CancellationToken token) {
        using Stream main = OpenLane(source, _lanes[0], budget, token);
        using Stream call = OpenLane(source, _lanes[1], budget, token);
        using Stream jump = OpenLane(source, _lanes[2], budget, token);
        using Stream service = OpenLane(source, _lanes[Bcj2Decoder.ServiceLane], budget, token);
        Bcj2Decoder.Decode(new[] { main, call, jump, service }, Size, sink.Write, token);
    }

    private static Stream OpenLane(Stream source, SevenZipBcj2Lane lane, ArchiveBlockBudget budget, CancellationToken token) {
        token.ThrowIfCancellationRequested();
        var packed = new BufferedStream(new SeekableReadWindowStream(source, lane.Packed.Offset, lane.Packed.Size,
            cancellationToken: token), 8192);
        // A direct slice escapes with its own lifetime. A compressed lane returns the admitted decoded bytes.
        bool keepPacked = false;
        try {
            if (lane.Packed.Crc is uint crc) SevenZipFolder.VerifyPackedChecksum(packed, crc, token);
            if (!lane.NeedsStaging) {
                keepPacked = true;
                return packed;
            }

            var staged = new ArchiveSpillStream();
            try {
                var sink = new LaneSink(staged, lane.Size, token);
                var decoder = LzmaFolderDecoder.CreateStreaming(lane.Dictionary, sink, budget, chargeChunkExpansion: false);
                if (lane.Coder.Method == SevenZipFolder.Lzma)
                    decoder.DecodeLzmaStreaming(packed, lane.Coder.Properties[0], budget, token);
                else
                    decoder.DecodeLzma2Streaming(packed, budget, token);
                if (sink.Written != lane.Size || packed.Position != packed.Length)
                    throw SevenZipInput.Invalid("A 7z BCJ2 upstream coder does not end at its declared boundaries.");
                staged.Position = 0;
                return new BufferedStream(staged, 8192);
            } catch {
                staged.Dispose();
                throw;
            }
        } finally {
            if (!keepPacked) packed.Dispose();
        }
    }

    private sealed class LaneSink(Stream destination, long size, CancellationToken token) : LzmaOutputSink {
        internal override long MaximumTotal => size;

        internal override void Admit(long total) {
            if (total > size) throw SevenZipInput.Invalid("The 7z BCJ2 upstream output exceeds its declared size.");
        }

        protected override void Consume(byte[] buffer, int offset, int count) =>
            WriteDestination(destination, buffer, offset, count, token);
    }
}

internal readonly record struct SevenZipBcj2Lane(SevenZipPackedStream Packed, SevenZipCoder Coder, long Size) {
    internal bool NeedsStaging => Coder.Method != SevenZipFolder.Copy;

    internal uint Dictionary {
        get {
            uint declared = Coder.Method == SevenZipFolder.Lzma
                ? Math.Max(4096u, ArchiveLittleEndian.Read32(Coder.Properties, 1))
                : LzmaFolderDecoder.Lzma2DictionarySize(Coder.Properties[0]);
            return (uint)Math.Min(declared, Size);
        }
    }
}