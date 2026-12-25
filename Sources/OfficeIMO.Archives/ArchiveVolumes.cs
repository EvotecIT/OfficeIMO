using OfficeIMO.Archives.Rar5;
using OfficeIMO.Archives.RarLegacy;
using OfficeIMO.Archives.SevenZip;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Archives;

/// <summary>Identifies the container of an ordered volume set from its leading bytes. Byte-split sets can have first
/// volumes shorter than a signature, so the leading bytes are read across volumes in order. When a 7z or ZIP prefix is
/// allowed, the bytes up to that prefix are scanned for the container's signature as well.</summary>
internal static class ArchiveVolumes {
    private const int SignatureLength = 8;
    private const int ChunkBytes = 64 * 1024;
    // The classic end record with the longest comment.
    private const int ZipTailLength = 22 + ushort.MaxValue;

    internal static ArchiveFormatKind? Detect(IReadOnlyList<string> volumePaths, int prefix,
        CancellationToken token) {
        var scan = new SignatureScan(prefix);
        var chunk = new byte[scan.ChunkLength];
        foreach (string path in volumePaths) {
            ArgumentException.ThrowIfNullOrWhiteSpace(path);
            using (var source = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read))
                Read(source, scan, chunk, null, token);
            if (scan.Complete) break;
        }
        ArchiveFormatKind? format = scan.Result();
        if (scan.FoundAfterPrefix) return ResolvePrefixed(volumePaths.Count, prefix, format, true, token,
            index => new FileStream(volumePaths[index], FileMode.Open, FileAccess.Read, FileShare.Read));
        if (format == ArchiveFormatKind.Cab) {
            using var first = new FileStream(volumePaths[0], FileMode.Open, FileAccess.Read, FileShare.Read);
            if (IsCabinetSlice(first)) return null;
        }
        if (format == null) {
            using var first = new FileStream(volumePaths[0], FileMode.Open, FileAccess.Read, FileShare.Read);
            if (IsSelfExtractingRar(first, token)) return ArchiveFormatKind.RarLegacy;
        }
        return format;
    }

    /// <summary>Decides between ZIP and 7z like a single archive with a prefix: the end record of a ZIP closes the set, and
    /// otherwise a 7z start header with a valid checksum counts. The prefix itself can hold the signature of either.</summary>
    private static ArchiveFormatKind? ResolvePrefixed(int count, int prefix, ArchiveFormatKind? found, bool ownsVolumes,
        CancellationToken token, Func<int, Stream> open) {
        using MemoryStream tail = Copy(ZipTailLength, fromEnd: true);
        if (OfficeArchiveSafety.HasTerminalZipEndRecord(tail, token)) return ArchiveFormatKind.Zip;
        using MemoryStream head = Copy(Math.Min(prefix, SevenZipEnvelope.MaximumPrefix) + SevenZipEnvelope.HeaderSize, fromEnd: false);
        return SevenZipEnvelope.TryFind(head, prefix, token, out _) ? ArchiveFormatKind.SevenZip : found;

        // Copies the first or last bytes of the joined volumes, however short each one is.
        MemoryStream Copy(int length, bool fromEnd) {
            var parts = new List<byte[]>();
            for (int step = 0; step < count && length > 0; step++) {
                Stream volume = open(fromEnd ? count - 1 - step : step);
                try {
                    var part = new byte[(int)Math.Min(volume.Length, length)];
                    volume.Position = fromEnd ? volume.Length - part.Length : 0;
                    SevenZipInput.Fill(volume, part, 0, part.Length, token);
                    parts.Add(part);
                    length -= part.Length;
                } finally {
                    if (ownsVolumes) volume.Dispose(); else volume.Position = 0;
                }
            }
            if (fromEnd) parts.Reverse();
            var joined = new MemoryStream();
            foreach (byte[] part in parts) joined.Write(part, 0, part.Length);
            joined.Position = 0;
            return joined;
        }
    }

    /// <summary>Whether a first volume is an executable module followed by a legacy RAR volume. A single archive cut into byte
    /// slices has no volume flag and stays unidentified here. Leaves the stream at its position.</summary>
    private static bool IsSelfExtractingRar(Stream first, CancellationToken token) =>
        RarLegacySignature.TryFind(first, token, out _, out bool isVolume) && isVolume;

    /// <summary>A cabinet volume holds its whole declared size; a first part shorter than that is a byte slice of one
    /// cabinet, such as the <c>.001</c> parts <see cref="ArchiveWriter"/> writes. Leaves the stream at its beginning.</summary>
    private static bool IsCabinetSlice(Stream first) {
        var header = new byte[12];
        int read = 0;
        while (read < header.Length) {
            int count = first.Read(header, read, header.Length - read);
            if (count == 0) break;
            read += count;
        }
        long length = first.Length;
        first.Position = 0;
        return read == header.Length && (uint)(header[8] | header[9] << 8 | header[10] << 16 | header[11] << 24) > length;
    }

    /// <summary>Checks that every volume is readable, then moves each seekable volume to its beginning. Returns the
    /// original positions, with -1 for nonseekable volumes, for <see cref="Restore"/>.</summary>
    internal static long[] Rewind(IReadOnlyList<Stream> volumes) {
        foreach (Stream volume in volumes)
            if (volume == null || !volume.CanRead) throw new ArgumentException("Every volume must be readable.", nameof(volumes));
        // Every position is read before any stream moves, so a stream listed twice keeps its original position.
        var positions = new long[volumes.Count];
        for (int index = 0; index < volumes.Count; index++)
            positions[index] = volumes[index].CanSeek ? volumes[index].Position : -1;
        try {
            foreach (Stream volume in volumes)
                if (volume.CanSeek) volume.Position = 0;
        } catch {
            Restore(volumes, positions);
            throw;
        }
        return positions;
    }

    /// <summary>Puts seekable volumes back where <see cref="Rewind"/> found them. Restoring in reverse order leaves a
    /// stream listed more than once at the position recorded for its first occurrence.</summary>
    internal static void Restore(IReadOnlyList<Stream> volumes, long[] positions) {
        for (int index = positions.Length - 1; index >= 0; index--)
            if (positions[index] >= 0 && volumes[index].CanSeek) volumes[index].Position = positions[index];
    }

    /// <summary>Reads the leading bytes of volumes positioned by <see cref="Rewind"/>, leaving seekable volumes at their
    /// beginning. Nonseekable volumes that are read are replaced in the returned list by wrappers that return the
    /// peeked bytes first. The peeked bytes count toward <paramref name="maxInputBytes"/>, so a large prefix allowance
    /// cannot make detection buffer more input than the operation may read.</summary>
    internal static ArchiveFormatKind? Detect(ref IReadOnlyList<Stream> volumes, int prefix,
        long maxInputBytes, CancellationToken token) {
        var scan = new SignatureScan(prefix);
        var chunk = new byte[scan.ChunkLength];
        Stream[]? replaced = null;
        long peekedTotal = 0;
        for (int index = 0; index < volumes.Count && !scan.Complete; index++) {
            Stream volume = volumes[index];
            if (volume.CanSeek) {
                Read(volume, scan, chunk, null, token);
                volume.Position = 0;
                continue;
            }
            var peeked = new MemoryStream();
            Read(volume, scan, chunk, peeked, token, ref peekedTotal, maxInputBytes);
            replaced ??= volumes.ToArray();
            replaced[index] = new PrefixedReadStream(peeked.GetBuffer(), (int)peeked.Length, volume);
        }
        if (replaced != null) volumes = replaced;
        ArchiveFormatKind? format = scan.Result();
        // Nonseekable volumes can't be searched to their end, so the first signature decides there.
        if (scan.FoundAfterPrefix) {
            IReadOnlyList<Stream> set = volumes;
            return set.All(volume => volume.CanSeek) ? ResolvePrefixed(set.Count, prefix, format, false, token, index => set[index]) : format;
        }
        // A nonseekable module would have to be buffered whole, so only a seekable first volume is searched.
        if (format == null && volumes[0].CanSeek && IsSelfExtractingRar(volumes[0], token)) return ArchiveFormatKind.RarLegacy;
        if (format != ArchiveFormatKind.Cab) return format;
        if (volumes[0].CanSeek) return IsCabinetSlice(volumes[0]) ? null : format;
        // A nonseekable first part has no length to compare, but every volume of a cabinet set starts with its own
        // header, while the second byte slice of one cabinet does not.
        return volumes.Count > 1 && !StartsWithCabinet(ref volumes, 1, ref peekedTotal, maxInputBytes, token) ? null : format;
    }

    private static bool StartsWithCabinet(ref IReadOnlyList<Stream> volumes, int index, ref long peekedTotal,
        long maxInputBytes, CancellationToken token) {
        Stream volume = volumes[index];
        var head = new byte[4];
        int read = 0;
        while (read < head.Length) {
            token.ThrowIfCancellationRequested();
            int count = volume.Read(head, read, head.Length - read);
            if (count == 0) break;
            read += count;
        }
        if (volume.CanSeek) volume.Position = 0;
        else {
            ArchiveLimits.Add(ref peekedTotal, read, maxInputBytes, "MaxInputBytes");
            Stream[] replaced = volumes.ToArray();
            replaced[index] = new PrefixedReadStream(head, read, volume);
            volumes = replaced;
        }
        return read == 4 && head[0] == (byte)'M' && head[1] == (byte)'S' && head[2] == (byte)'C' && head[3] == (byte)'F';
    }

    private static void Read(Stream source, SignatureScan scan, byte[] chunk, MemoryStream? peeked, CancellationToken token) {
        long unused = 0;
        Read(source, scan, chunk, peeked, token, ref unused, long.MaxValue);
    }

    private static void Read(Stream source, SignatureScan scan, byte[] chunk, MemoryStream? peeked, CancellationToken token,
        ref long peekedTotal, long maxPeekedBytes) {
        while (!scan.Complete) {
            token.ThrowIfCancellationRequested();
            int read = source.Read(chunk, 0, scan.NextReadLength(chunk.Length));
            if (read == 0) return;
            if (peeked != null) {
                ArchiveLimits.Add(ref peekedTotal, read, maxPeekedBytes, "MaxInputBytes");
                peeked.Write(chunk, 0, read);
            }
            scan.Add(chunk, read);
        }
    }

    /// <summary>Follows the leading bytes of a volume set: the signature at offset zero first, then, when allowed, a 7z
    /// or ZIP signature that starts within the prefix allowance.</summary>
    private sealed class SignatureScan {
        private readonly byte[] _head = new byte[SignatureLength];
        private readonly byte[] _window = new byte[6];
        private readonly int _sevenZipPrefix, _zipPrefix;
        private readonly long _limit;
        private int _headLength;
        private long _count;
        private ArchiveFormatKind? _leading, _prefixed;
        private bool _headClassified;

        internal SignatureScan(int prefix) {
            _zipPrefix = Math.Max(prefix, 0);
            _sevenZipPrefix = Math.Min(_zipPrefix, SevenZipEnvelope.MaximumPrefix);
            _limit = Math.Max(SignatureLength, Math.Max(_sevenZipPrefix > 0 ? _sevenZipPrefix + 6L : 0, _zipPrefix > 0 ? _zipPrefix + 4L : 0));
        }

        internal int ChunkLength => (int)Math.Min(ChunkBytes, _limit);

        internal bool Complete => _leading != null || _headClassified && _prefixed != null || _count >= _limit;

        /// <summary>Whether <see cref="Result"/> comes from a signature after a prefix.</summary>
        internal bool FoundAfterPrefix => _leading == null && _prefixed != null;

        internal int NextReadLength(int available) => (int)Math.Min(available, _limit - _count);

        internal void Add(byte[] bytes, int length) {
            for (int index = 0; index < length && !Complete; index++) {
                byte value = bytes[index];
                if (_headLength < SignatureLength) _head[_headLength++] = value;
                Buffer.BlockCopy(_window, 1, _window, 0, _window.Length - 1);
                _window[_window.Length - 1] = value;
                _count++;
                if (_prefixed == null) _prefixed = MatchPrefixed();
                if (_headLength == SignatureLength && !_headClassified) {
                    _headClassified = true;
                    _leading = Classify(_head, _headLength);
                }
            }
        }

        private ArchiveFormatKind? MatchPrefixed() {
            if (_sevenZipPrefix > 0 && _count >= 6 && _count - 6 <= _sevenZipPrefix
                && SevenZipArchive.HasSignature(_window, 0, _window.Length)) return ArchiveFormatKind.SevenZip;
            if (_zipPrefix > 0 && _count >= 4 && _count - 4 <= _zipPrefix && _window[2] == 'P' && _window[3] == 'K'
                && (_window[4] == 3 && _window[5] == 4 || _window[4] == 5 && _window[5] == 6)) return ArchiveFormatKind.Zip;
            return null;
        }

        /// <summary>The multi-volume container, or null for byte slices of an archive that is read as one stream.</summary>
        internal ArchiveFormatKind? Result() {
            if (!_headClassified) _leading = Classify(_head, _headLength);
            return _leading ?? _prefixed;
        }
    }

    private static ArchiveFormatKind? Classify(byte[] bytes, int length) {
        if (SevenZipArchive.HasSignature(bytes, length)) return ArchiveFormatKind.SevenZip;
        if (Rar5Signature.IsRar5(bytes, length)) return ArchiveFormatKind.Rar5;
        if (Rar5Signature.IsRar4(bytes, length)) return ArchiveFormatKind.RarLegacy;
        if (length >= 4 && bytes[0] == 'M' && bytes[1] == 'S' && bytes[2] == 'C' && bytes[3] == 'F') return ArchiveFormatKind.Cab;
        // A local file header, the split-archive marker, the single-segment "PK00" marker or an empty archive's end record.
        if (length >= 4 && bytes[0] == 'P' && bytes[1] == 'K'
            && (bytes[2] == 3 && bytes[3] == 4 || bytes[2] == 7 && bytes[3] == 8 || bytes[2] == '0' && bytes[3] == '0'
                || bytes[2] == 5 && bytes[3] == 6))
            return ArchiveFormatKind.Zip;
        return null;
    }

    /// <summary>Returns peeked bytes before the rest of a nonseekable stream. The inner stream is left open.</summary>
    private sealed class PrefixedReadStream : Stream {
        private readonly byte[] _prefix;
        private readonly int _prefixLength;
        private readonly Stream _inner;
        private int _offset;
        internal PrefixedReadStream(byte[] prefix, int prefixLength, Stream inner) {
            _prefix = prefix; _prefixLength = prefixLength; _inner = inner;
        }
        public override bool CanRead => true;
        public override bool CanSeek => false;
        public override bool CanWrite => false;
        public override long Length => throw new NotSupportedException();
        public override long Position { get => throw new NotSupportedException(); set => throw new NotSupportedException(); }
        public override int Read(byte[] buffer, int offset, int count) {
            if (_offset < _prefixLength) {
                int copied = Math.Min(count, _prefixLength - _offset);
                Buffer.BlockCopy(_prefix, _offset, buffer, offset, copied);
                _offset += copied;
                return copied;
            }
            return _inner.Read(buffer, offset, count);
        }
        public override void Flush() { }
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
    }
}
