using OfficeIMO.Core.Internal;

namespace OfficeIMO.Archives;

public static partial class ArchiveRecovery {
    private const int TarBlock = 512;

    private static (string?, long?) RecoverTar(Stream data, StreamCodec codec, bool named, ArchiveLimits limits, Sink sink,
        CancellationToken token) {
        if (codec == StreamCodec.None) {
            ScanTar(data, compressed: false, limits, sink, ArchiveIntegrityChecks.Structure, token);
            return (null, null);
        }
        using var staged = new ArchiveSpillStream(temporaryLimit: limits.TemporaryBytes);
        string? error = null;
        long? offset = null;
        bool checksummed = false;
        data.Position = 0;
        try {
            // The same staging allowance as reading: the expansion limit plus header room per entry and for the end record.
            long cap = Saturating(Saturating(limits.Expanded, 8192L * limits.Entries), 1024L * 1024);
            checksummed = StreamCodecs.Decompress(codec, data, staged, cap, limits, sink.Work, token,
                keepDamagedPrefix: true).Checksummed;
        } catch (OfficeInvalidFileException decoding) {
            error = decoding.Message;
            offset = decoding.Offset;
        } catch (Exception decoding) when (decoding is InvalidDataException or EndOfStreamException) {
            error = decoding.Message;
        }
        staged.Position = 0;
        // Only a detected wrapper can hold a single file; a damaged first header still leaves later headers to find. A
        // stream that decodes to no TAR evidence before its damage is refused too, unless the caller named the format.
        if (!named && !StartsAsTar(staged, token) && new TarHeaderFinder(staged).Find(0, token) < 0)
            throw new NotSupportedException(error == null
                ? "The compressed content is not a TAR archive; decompress it instead."
                : "The compressed content holds no TAR header before its damage (" + error + "); name the TAR format to recover it.");
        ScanTar(staged, compressed: true, limits, sink,
            ArchiveIntegrityChecks.Structure | (error == null && checksummed ? ArchiveIntegrityChecks.Checksum : 0), token);
        return (error, offset);
    }

    /// <summary>Reads members header by header and, after a damaged header or body, resumes at the next checksum-valid
    /// header block.</summary>
    private static void ScanTar(Stream tar, bool compressed, ArchiveLimits limits, Sink sink, ArchiveIntegrityChecks checks,
        CancellationToken token) {
        long length = tar.Length, position = 0, gapStart = 0, metadata = 0;
        var finder = new TarHeaderFinder(tar);
        int attempted = 0;
        string? gapReason = null;
        while (position <= length - TarBlock) {
            token.ThrowIfCancellationRequested();
            long resume;
            using (var window = new SeekableReadWindowStream(tar, position, length - position, cancellationToken: token)) {
                // The entry-count and metadata limits span the whole scan, not each resynchronized reader.
                var reader = new TarArchiveContent.TarHeaderReader(window, limits, checkEntrySize: false, attempted, metadata);
                while (true) {
                    long start = position + reader.Position;
                    TarArchiveEntry? entry;
                    try {
                        entry = reader.Next(token);
                    } catch (Exception error) when (error is OfficeInvalidFileException or InvalidDataException or NotSupportedException) {
                        // The reader stays on the header block it could not use; the scan resumes after it.
                        gapReason ??= error.Message;
                        resume = position + reader.Position + TarBlock;
                        break;
                    }
                    if (entry == null) {
                        // An end-of-archive marker, or the end of the input; later blocks may still hold members.
                        resume = position + reader.Position;
                        break;
                    }
                    string? reason = Add(entry, window, start, compressed, checks, sink, token);
                    if (reason != null) {
                        gapReason ??= reason;
                        continue;
                    }
                    if (start > gapStart) sink.SkippedRanges.Add(new ArchiveSkippedRange(gapStart, start - gapStart, gapReason ?? DescribeTar(tar, gapStart, start, token)));
                    gapStart = position + reader.Position;
                    gapReason = null;
                }
                attempted = reader.Count;
                metadata = reader.MetadataBytes;
            }
            position = finder.Find(resume, token);
            if (position < 0) break;
        }
        if (length > gapStart) sink.SkippedRanges.Add(new ArchiveSkippedRange(gapStart, length - gapStart, gapReason ?? DescribeTar(tar, gapStart, length, token)));
    }

    private static string? Add(TarArchiveEntry entry, Stream window, long offset, bool compressed, ArchiveIntegrityChecks checks,
        Sink sink, CancellationToken token) {
        if (TarArchiveContent.RelativeName(entry.Name) is not { } path) return "The member names the archive's root, which holds nothing of its own.";
        try {
            path = sink.Normalize(path);
        } catch (OfficeInvalidFileException invalid) {
            return invalid.Message;
        }
        if (!sink.Select(path, entry.Kind)) return null;
        DateTimeOffset? time = entry.LastWriteTime;
        ArchiveWriteEntry? written;
        try {
            written = entry.Kind switch {
                ArchiveEntryKind.File => ArchiveWriteEntry.File(path, () => entry.OpenPayload(window, token), time, entry.Mode),
                ArchiveEntryKind.Directory => ArchiveWriteEntry.Directory(path, time, entry.Mode),
                ArchiveEntryKind.SymbolicLink => ArchiveWriteEntry.SymbolicLink(path, entry.LinkTarget!, time),
                ArchiveEntryKind.HardLink when TarArchiveContent.RelativeName(entry.LinkTarget!) is { } target =>
                    ArchiveWriteEntry.HardLink(path, target, time),
                _ => null
            };
        } catch (ArgumentException invalid) {
            // A checksum-valid header can still carry metadata no archive can store, such as an empty link target.
            return invalid.Message;
        }
        if (written == null)
            return entry.Kind == ArchiveEntryKind.HardLink ? "The hard link names the archive's root." : "Device, FIFO and socket members are not recovered.";
        // Copying a member is charged as a TAR read is: a compressed TAR's stored bytes were charged when it was staged,
        // leaving only a sparse member's holes.
        bool file = entry.Kind == ArchiveEntryKind.File;
        long length = file ? entry.Length : 0;
        return sink.TryAdd(written.WithTarExtensions(entry.Extensions), offset, entry.Length, checks, charged: false, token,
            (length, file ? entry.ReadExpansion(compressed) : 0, length));
    }

    private static bool StartsAsTar(Stream tar, CancellationToken token) {
        // Two blocks, so an empty archive's end-of-archive marker is recognized.
        var block = new byte[2 * TarBlock];
        int length = Fill(tar, 0, block, token);
        tar.Position = 0;
        return TarArchiveContent.IsHeader(block, length) || TarArchiveContent.IsEmptyArchive(tar, block, length, token);
    }

    /// <summary>Finds checksum-valid TAR headers. It keeps the blocks it last read, so resynchronizing again within them
    /// reads nothing twice.</summary>
    private sealed class TarHeaderFinder {
        private readonly Stream _tar;
        private readonly byte[] _buffer = new byte[128 * TarBlock], _block = new byte[TarBlock];
        private long _start = -1;
        private int _count;

        internal TarHeaderFinder(Stream tar) => _tar = tar;

        /// <summary>Returns the first block at or after <paramref name="from"/>, rounded up to a block boundary, that is a
        /// checksum-valid TAR header, or -1.</summary>
        internal long Find(long from, CancellationToken token) {
            long length = _tar.Length;
            for (long position = (from + TarBlock - 1) / TarBlock * TarBlock; position <= length - TarBlock; position += TarBlock) {
                if (_start < 0 || position < _start || position + TarBlock > _start + _count) {
                    token.ThrowIfCancellationRequested();
                    _start = position;
                    _count = Fill(_tar, position, _buffer, token);
                    if (_count < TarBlock) return -1;
                }
                int index = (int)(position - _start);
                if (_buffer[index] == 0 && _buffer[index + 257] != (byte)'u') continue;
                Buffer.BlockCopy(_buffer, index, _block, 0, TarBlock);
                if (TarArchiveContent.IsHeader(_block, TarBlock)) return position;
            }
            return -1;
        }
    }

    private static string DescribeTar(Stream tar, long start, long end, CancellationToken token) {
        var buffer = new byte[64 * 1024];
        for (long position = start; position < end;) {
            int read = Fill(tar, position, buffer, token, (int)Math.Min(buffer.Length, end - position));
            if (read == 0) break;
            for (int index = 0; index < read; index++)
                if (buffer[index] != 0) return "The bytes hold no valid TAR header.";
            position += read;
        }
        return "Zero blocks, such as the end-of-archive marker and its padding.";
    }

    private static int Fill(Stream source, long offset, byte[] buffer, CancellationToken token, int? count = null) {
        int wanted = count ?? buffer.Length, total = 0, read;
        source.Position = offset;
        while (total < wanted && (read = source.Read(buffer, total, wanted - total)) > 0) {
            token.ThrowIfCancellationRequested();
            total += read;
        }
        return total;
    }

    private static long Saturating(long left, long right) => left > long.MaxValue - right ? long.MaxValue : left + right;
}
