using System.Text;
using OfficeIMO.Core.Internal;
using OfficeIMO.Drawing;

namespace OfficeIMO.Archives;

/// <summary>Settings for writing a gzip (RFC 1952) member.</summary>
internal sealed class GZipWriterOptions {
    private ArchiveCompressionLevel _compressionLevel;

    /// <summary>Encoder effort for compressed output. Defaults to <see cref="ArchiveCompressionLevel.Default"/>.</summary>
    public ArchiveCompressionLevel CompressionLevel {
        get => _compressionLevel;
        set => _compressionLevel = ArchiveCompressionLevels.Validate(value);
    }

    /// <summary>Optional original file name (FNAME), stored as ISO-8859-1. Omitted by default.</summary>
    public string? FileName { get; set; }
    /// <summary>Optional modification time (MTIME). Defaults to zero, which RFC 1952 defines as "no time stamp",
    /// so the output depends only on the content.</summary>
    public DateTimeOffset? ModificationTime { get; set; }
}

/// <summary>The outcome of decompressing a gzip stream.</summary>
internal sealed class GZipReadResult {
    internal GZipReadResult(string? fileName, DateTimeOffset? modificationTime, int members, long length) {
        FileName = fileName; ModificationTime = modificationTime; MemberCount = members; Length = length;
    }
    /// <summary>The first member's FNAME field, or null when absent.</summary>
    public string? FileName { get; }
    /// <summary>The first member's MTIME field, or null when it is zero.</summary>
    public DateTimeOffset? ModificationTime { get; }
    /// <summary>Number of concatenated gzip members read.</summary>
    public int MemberCount { get; }
    /// <summary>Total decompressed bytes written to the destination.</summary>
    public long Length { get; }
}

/// <summary>Reads and writes gzip (RFC 1952) streams. Writing uses the same deterministic Deflate encoder as the ZIP writer;
/// reading verifies every member's CRC-32 and length and accepts concatenated members.</summary>
internal static class GZipArchive {
    /// <summary>Returns a stream that compresses everything written to it as one gzip member. Disposing it writes the trailer.</summary>
    public static Stream CreateWriter(Stream destination, GZipWriterOptions? options = null, bool leaveOpen = false) {
        ArgumentNullException.ThrowIfNull(destination);
        if (!destination.CanWrite) throw new ArgumentException("A writable destination stream is required.", nameof(destination));
        return new GZipWriteStream(destination, options ?? new GZipWriterOptions(), leaveOpen);
    }

    /// <summary>Compresses the source from its current position to its end as one gzip member. Both streams stay open.</summary>
    public static void Compress(Stream source, Stream destination, GZipWriterOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(source);
        using Stream writer = CreateWriter(destination, options, leaveOpen: true);
        var buffer = new byte[81920];
        int read;
        while ((read = source.Read(buffer, 0, buffer.Length)) > 0) {
            cancellationToken.ThrowIfCancellationRequested();
            writer.Write(buffer, 0, read);
        }
    }

    /// <summary>Decompresses every member of a gzip stream into the destination, verifying checksums and lengths.
    /// Input is bounded by <see cref="ArchiveDecompressionOptions.MaxInputBytes"/>; output by the smaller of
    /// <see cref="ArchiveDecompressionOptions.MaxEntryBytes"/> and <see cref="ArchiveDecompressionOptions.MaxExpandedBytes"/>, and it is charged to
    /// the operation budget as selected bytes.
    /// Nonseekable input is snapshotted first. The source stays open.</summary>
    /// <exception cref="OfficeInvalidFileException">The input is not gzip, is truncated, or fails a checksum.</exception>
    /// <exception cref="OfficeLimitExceededException">A configured limit is exceeded.</exception>
    public static GZipReadResult Decompress(Stream source, Stream destination, ArchiveDecompressionOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(source);
        ArgumentNullException.ThrowIfNull(destination);
        var limits = (options ?? new ArchiveDecompressionOptions()).Limits();
        using Stream? snapshot = source.CanSeek ? null : ArchiveFormatReader.Snapshot(source, limits, cancellationToken);
        Stream input = snapshot ?? source;
        if (snapshot == null) {
            ArchiveLimits.Check(input.Length - input.Position, limits.Input, nameof(ArchiveDecompressionOptions.MaxInputBytes));
            limits.Operation.AdmitInput(input.Length - input.Position);
        }
        bool entryLimit = limits.Entry <= limits.Expanded;
        return GZipContent.Decompress(input, destination, entryLimit ? limits.Entry : limits.Expanded, limits,
            entryLimit ? nameof(ArchiveDecompressionOptions.MaxEntryBytes) : nameof(ArchiveDecompressionOptions.MaxExpandedBytes), cancellationToken, selected: true, singleBuffer: options?.OperationBudget == null);
    }
}

internal static class GZipContent {
    internal const int HeaderTextLimit = 64 * 1024;

    internal static bool HasSignature(byte[] bytes, int length) => length >= 3 && bytes[0] == 0x1f && bytes[1] == 0x8b && bytes[2] == 8;

    private const string Format = "gzip";

    internal sealed class Header {
        internal string? FileName;
        internal DateTimeOffset? ModificationTime;
    }

    /// <summary>Writes the output of a damaged Deflate stream up to the point where it stops decoding.</summary>
    /// <remarks>The inflater loses the bytes of a read that ends in an error, so after a failing pass the stream is decoded
    /// again and the bytes after the last complete read are written one at a time.</remarks>
    private static void DecodePrefix(Stream source, long start, long length, Stream destination, long remaining,
        ArchiveBlockBudget budget, byte[] buffer, CancellationToken token) {
        long produced = 0;
        if (Inflate(buffer.Length)) Inflate(1);

        // Returns whether decoding stopped at damage rather than at the end of the stream or the allowance.
        bool Inflate(int chunk) {
            long written = produced, skipped = 0;
            try {
                using var inflater = OfficeDeflateStreamValidator.OpenInflateStream(
                    new ChargedReadStream(new SeekableReadWindowStream(source, start, length - start, cancellationToken: token), budget),
                    remaining, token);
                while (skipped < written) {
                    int read = inflater.Read(buffer, 0, (int)Math.Min(buffer.Length, written - skipped));
                    if (read <= 0) return false;
                    budget.ChargeDone(0, read); // decoded again, so counted as work only
                    skipped += read;
                }
                int count;
                while (produced < remaining && (count = inflater.Read(buffer, 0, (int)Math.Min(chunk, remaining - produced))) > 0) {
                    token.ThrowIfCancellationRequested();
                    budget.ChargeDone(count, count);
                    destination.Write(buffer, 0, count);
                    produced += count;
                }
                return false;
            } catch (Exception error) when (error is InvalidDataException or OfficeInvalidFileException or EndOfStreamException) {
                // The damage ends the prefix; the caller reports it.
                return true;
            }
        }
    }

    /// <summary>Charges every compressed byte a replay reads as work, including reads that end before any output.</summary>
    private sealed class ChargedReadStream : Stream {
        private readonly Stream _inner;
        private readonly ArchiveBlockBudget _budget;
        internal ChargedReadStream(Stream inner, ArchiveBlockBudget budget) { _inner = inner; _budget = budget; }
        public override bool CanRead => true;
        public override bool CanSeek => _inner.CanSeek;
        public override bool CanWrite => false;
        public override long Length => _inner.Length;
        public override long Position { get => _inner.Position; set => _inner.Position = value; }
        public override int Read(byte[] buffer, int offset, int count) {
            int read = _inner.Read(buffer, offset, count);
            _budget.ChargeDone(0, read);
            return read;
        }
        public override void Flush() { }
        public override long Seek(long offset, SeekOrigin origin) => _inner.Seek(offset, origin);
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
        protected override void Dispose(bool disposing) {
            if (disposing) _inner.Dispose();
            base.Dispose(disposing);
        }
    }

    /// <summary>Reads one member header at the current position, leaving the stream at the first Deflate byte.</summary>
    internal static Header ReadHeader(Stream source) {
        long origin = source.Position;
        var bytes = new List<byte>(16);
        OfficeInvalidFileException Corrupt(string message) => ArchiveCorruption.At(origin + bytes.Count, message);
        int Next() {
            int value = source.ReadByte();
            if (value < 0) throw Corrupt("The gzip header is truncated.");
            bytes.Add((byte)value);
            return value;
        }
        if (Next() != 0x1f || Next() != 0x8b) throw ArchiveCorruption.At(origin, "The gzip signature is missing.");
        if (Next() != 8) throw new NotSupportedException("The gzip member uses a compression method other than Deflate.");
        int flags = Next();
        if ((flags & 0xe0) != 0) throw ArchiveCorruption.At(origin + 3, "The gzip header sets reserved flags.");
        uint mtime = (uint)(Next() | Next() << 8 | Next() << 16 | Next() << 24);
        Next(); Next();
        var header = new Header { ModificationTime = mtime == 0 ? null : DateTimeOffset.FromUnixTimeSeconds(mtime) };
        if ((flags & 0x04) != 0) {
            int extra = Next() | Next() << 8;
            for (int index = 0; index < extra; index++) Next();
        }
        if ((flags & 0x08) != 0) header.FileName = ReadText(Next, Corrupt, "file name");
        if ((flags & 0x10) != 0) ReadText(Next, Corrupt, "comment");
        if ((flags & 0x02) != 0) {
            uint expected = OfficeCrc32.Complete(OfficeCrc32.Append(OfficeCrc32.Begin(), bytes.ToArray(), 0, bytes.Count)) & 0xffff;
            long checksumOffset = origin + bytes.Count;
            int stored = Next() | Next() << 8;
            if (stored != expected) throw ArchiveCorruption.At(checksumOffset, "The gzip header checksum does not match.");
        }
        return header;
    }

    private static string ReadText(Func<int> next, Func<string, OfficeInvalidFileException> corrupt, string field) {
        var text = new StringBuilder();
        int value;
        while ((value = next()) != 0) {
            if (text.Length == HeaderTextLimit) throw corrupt("The gzip " + field + " is too long.");
            text.Append((char)value);
        }
        return text.ToString();
    }

#if NET8_0_OR_GREATER
    // A standalone in-memory member can use the same bounded decoder as package parts.
    // ISIZE is only a hint. Never grow the caller's buffer from it. A concatenated
    // stream, padding or an inexact hint goes back through the member scanner.
    private static bool TrySingleMember(Stream source, Stream destination, long remaining, ArchiveLimits limits,
        ArchiveBlockBudget budget, CancellationToken token, out int size) {
        size = 0;
        long start = source.Position;
        long payload = source.Length - start - 8;
        if (source.GetType() != typeof(MemoryStream) || destination.GetType() != typeof(MemoryStream)
            || payload < 2 || payload > 128 * 1024 * 1024) return false;
        var target = (MemoryStream)destination;
        if (!target.CanWrite || target.Length != 0 || target.Position != 0 || !target.TryGetBuffer(out var segment)
            || segment.Offset != 0) return false;
        Span<byte> trailer = stackalloc byte[8];
        source.Position = start + payload;
        int read = source.Read(trailer);
        source.Position = start;
        if (read != 8) return false;
        size = System.Buffers.Binary.BinaryPrimitives.ReadInt32LittleEndian(trailer.Slice(4));
        if (size <= 0 || size > remaining || size > target.Capacity || payload + size > limits.DecompressionWork.MaxBytes)
            return false;

        byte[] packed = System.Buffers.ArrayPool<byte>.Shared.Rent((int)payload);
        bool complete = false;
        try {
            if (source.Read(packed, 0, (int)payload) != payload) return false;
            target.SetLength(size);
            byte[] output = segment.Array!;
            // The exact decoder does not report partial progress. Reserve its bounded
            // input and output work even if the member scanner has to start over.
            budget.Charge(0, payload + size);
            if (!OfficeDeflateStreamValidator.TryInflateExact(packed, 0, (int)payload, output, size, null, token))
                return false;
            budget.Charge(size, 0, size);
            source.Position = start + payload + 8;
            if (OfficeCrc32.Compute(output, 0, size) != System.Buffers.Binary.BinaryPrimitives.ReadUInt32LittleEndian(trailer))
                throw ArchiveCorruption.At(start + payload, "The gzip member checksum does not match.");
            target.Position = size;
            complete = true;
            return true;
        } finally {
            System.Buffers.ArrayPool<byte>.Shared.Return(packed, clearArray: true);
            if (!complete) {
                target.SetLength(0);
                source.Position = start;
            }
        }
    }
#endif

    /// <summary>Decodes one gzip member that fills the source from its current position, in a single pass sized by the
    /// member's stored length.</summary>
    /// <remarks>Returns null when the input is anything else, including damaged, or a limit might not allow it. Nothing is
    /// charged then, <paramref name="attempted"/> is the most work that was done, and the source is back at its start, but <paramref name="destination"/> can hold part of the content.
    /// The caller empties it and lets <see cref="Decompress"/> measure each member, which finds the exact problem.
    /// Content of at most <paramref name="memoryLimit"/> bytes from an input in memory is returned in
    /// <paramref name="content"/> instead, and nothing is written to <paramref name="destination"/>.</remarks>
    internal static GZipReadResult? TryDecompressOnce(Stream source, Stream destination, long maximumOutput, long memoryLimit,
        ArchiveBlockBudget budget, CancellationToken token, out byte[]? content, out long attempted) {
        content = null;
        attempted = 0;
        long decoded = 0;
        long origin = source.Position;
        GZipReadResult? result = null;
        try {
            Header header = ReadHeader(source);
            long start = source.Position, packed = source.Length - start - 8;
            if (packed < 2) return null;
            var trailer = new byte[8];
            source.Position = start + packed;
            if (ReadFully(source, trailer) != 8) return null;
            uint checksum = ArchiveLittleEndian.Read32(trailer, 0);
            long size = ArchiveLittleEndian.Read32(trailer, 4);
            // Deflate can't pack tighter than 258 bytes into two bits, and a stored length wraps at 4 GiB.
            if (size == 0 || size > 1032 * packed || size > maximumOutput || !budget.Allows(size, packed + size)) return null;
            attempted = packed + size;
            uint crc;
#if NET8_0_OR_GREATER
            if (size <= memoryLimit && source is MemoryStream memory && memory.TryGetBuffer(out ArraySegment<byte> input)) {
                byte[] output = ArchiveBuffers.Allocate((int)size);
                if (!OfficeDeflateStreamValidator.TryInflateExact(input.Array!, input.Offset + (int)start, (int)packed, output, output.Length,
                        publish: count => decoded = count, token)) return null;
                crc = OfficeCrc32.Compute(output, 0, output.Length);
                content = output;
            } else
#endif
            {
                crc = OfficeCrc32.Begin();
                var buffer = new byte[81920];
                using Stream inflater = OfficeDeflateStreamValidator.OpenInflateStream(
                    new SeekableReadWindowStream(source, start, packed, cancellationToken: token), size, token);
                int read;
                while ((read = inflater.Read(buffer, 0, buffer.Length)) > 0) {
                    decoded += read;
                    token.ThrowIfCancellationRequested();
                    crc = OfficeCrc32.Append(crc, buffer, 0, read);
                    destination.Write(buffer, 0, read);
                }
                crc = OfficeCrc32.Complete(crc);
            }
            if (crc != checksum) return null;
            budget.Charge(size, packed + size);
            source.Position = source.Length;
            result = new GZipReadResult(header.FileName, header.ModificationTime, 1, size);
            return result;
        } catch (Exception error) when (error is InvalidDataException or OfficeInvalidFileException or OfficeLimitExceededException or NotSupportedException) {
            return null;
        } catch {
            budget.Spend(decoded);
            throw;
        } finally {
            if (result == null) {
                content = null;
                source.Position = origin;
            }
        }
    }

    /// <summary>Decompresses all members from the current position of a seekable stream.</summary>
    /// <remarks>Normal reads write nothing of a member that fails validation. With <c>keepDamagedPrefix</c>, for
    /// recovery, what a damaged member still decodes is written before the error is thrown.</remarks>
    internal static GZipReadResult Decompress(Stream source, Stream destination, long maximumOutput, ArchiveLimits limits,
        string limitName, CancellationToken token, bool selected = false, ArchiveBlockBudget? budget = null,
        bool keepDamagedPrefix = false, bool singleBuffer = false) {
        budget ??= new ArchiveBlockBudget(limits);
        long length = source.Length;
        long total = 0;
        int members = 0;
        Header? first = null;
        byte[]? buffer = null;
        while (true) {
            token.ThrowIfCancellationRequested();
            Header header = ReadHeader(source);
            first ??= header;
            members++;
            long start = source.Position;
            long remaining = maximumOutput - total;
#if NET8_0_OR_GREATER
            if (singleBuffer && members == 1 && TrySingleMember(source, destination, remaining, limits, budget, token, out int size))
                return new GZipReadResult(header.FileName, header.ModificationTime, 1, size);
#endif
            buffer ??= new byte[81920];
            long consumed = 0, expected = 0;
            bool valid, charged = false;
            try {
                valid = OfficeDeflateStreamValidator.TryMeasure(source, length - start, remaining, budget.RemainingWork, out consumed, out expected,
                    out bool exceeded, out bool tooMuchWork, token);
                if (exceeded) throw ArchiveLimits.Exceeded(limitName, maximumOutput);
                if (tooMuchWork) throw budget.WorkExceeded();
                if (valid) {
                    budget.Charge(expected, consumed + expected);
                    charged = true;
                }
            } finally {
                // The measurement read the member once already; it is work even though nothing is kept from it.
                if (!charged) budget.Spend(consumed + expected);
            }
            if (!valid) {
                if (keepDamagedPrefix) DecodePrefix(source, start, length, destination, remaining, budget, buffer, token);
                throw ArchiveCorruption.At(start, "The gzip member contains truncated or invalid Deflate data.");
            }
            // Standalone gzip output is the caller's content; for .tar.gz the TAR members are charged when selected.
            if (selected) limits.Operation.Select(expected);
            uint crc = OfficeCrc32.Begin();
            long produced = 0;
            using (var inflater = OfficeDeflateStreamValidator.OpenInflateStream(
                new SeekableReadWindowStream(source, start, consumed, cancellationToken: token), expected, token)) {
                int read;
                while ((read = inflater.Read(buffer, 0, buffer.Length)) > 0) {
                    token.ThrowIfCancellationRequested();
                    if (read > expected - produced) throw ArchiveCorruption.At(start, "The gzip member expands beyond its validated length.");
                    crc = OfficeCrc32.Append(crc, buffer, 0, read);
                    destination.Write(buffer, 0, read);
                    produced += read;
                }
            }
            if (produced != expected) throw ArchiveCorruption.At(start, "The gzip member is shorter than its validated length.");
            source.Position = start + consumed;
            long trailerOffset = start + consumed;
            var trailer = new byte[8];
            if (ReadFully(source, trailer) != 8) throw ArchiveCorruption.At(trailerOffset, "The gzip trailer is truncated.");
            uint storedCrc = (uint)(trailer[0] | trailer[1] << 8 | trailer[2] << 16 | trailer[3] << 24);
            uint storedSize = (uint)(trailer[4] | trailer[5] << 8 | trailer[6] << 16 | trailer[7] << 24);
            if (storedCrc != OfficeCrc32.Complete(crc)) throw ArchiveCorruption.At(trailerOffset, "The gzip member checksum does not match.");
            if (storedSize != unchecked((uint)produced)) throw ArchiveCorruption.At(trailerOffset + 4, "The gzip member length does not match its trailer.");
            total += produced;
            if (source.Position == length) break;
            int b1 = source.ReadByte(), b2 = source.ReadByte();
            source.Position -= b2 < 0 ? 1 : 2;
            if (b1 == 0x1f && b2 == 0x8b) continue;
            // Tape and block devices pad with zeros after the last member; anything else is not gzip data.
            while (true) {
                long chunkOffset = source.Position;
                int read = source.Read(buffer, 0, buffer.Length);
                if (read == 0) break;
                for (int index = 0; index < read; index++)
                    if (buffer[index] != 0) throw ArchiveCorruption.At(chunkOffset + index, "Unexpected data follows the last gzip member.");
            }
            break;
        }
        return new GZipReadResult(first!.FileName, first.ModificationTime, members, total);
    }


    private static int ReadFully(Stream source, byte[] buffer) {
        int total = 0, read;
        while (total < buffer.Length && (read = source.Read(buffer, total, buffer.Length - total)) > 0) total += read;
        return total;
    }
}

internal sealed class GZipWriteStream : Stream {
    private readonly Stream _destination;
    private readonly bool _leaveOpen;
    private readonly ArchiveDeflateEncoder _encoder;
    private uint _crc = OfficeCrc32.Begin();
    private long _length;
    private bool _closed;

    internal GZipWriteStream(Stream destination, GZipWriterOptions options, bool leaveOpen) {
        _destination = destination; _leaveOpen = leaveOpen;
        byte[]? name = null;
        if (options.FileName != null) {
            if (options.FileName.Length == 0 || options.FileName.Any(character => character == 0 || character > 0xff))
                throw new ArgumentException("The gzip file name must be nonempty ISO-8859-1 text without NUL characters.", nameof(options));
            name = options.FileName.Select(character => (byte)character).ToArray();
        }
        long seconds = options.ModificationTime?.ToUnixTimeSeconds() ?? 0;
        if (seconds < 0 || seconds > uint.MaxValue) throw new ArgumentOutOfRangeException(nameof(options), "The gzip time must fall between 1970 and 2106.");
        var header = new LittleEndianWriter();
        header.Bytes(new byte[] { 0x1f, 0x8b, 8, name == null ? (byte)0 : (byte)0x08 }).UInt32((uint)seconds).Bytes(new byte[] { 0, 255 });
        if (name != null) header.Bytes(name).Bytes(new byte[] { 0 });
        header.WriteTo(destination);
        _encoder = new ArchiveDeflateEncoder(destination, options.CompressionLevel);
    }

    public override bool CanRead => false;
    public override bool CanSeek => false;
    public override bool CanWrite => !_closed;
    public override long Length => throw new NotSupportedException();
    public override long Position { get => _length; set => throw new NotSupportedException(); }
    public override void Flush() { }
    public override int Read(byte[] buffer, int offset, int count) => throw new NotSupportedException();
    public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
    public override void SetLength(long value) => throw new NotSupportedException();
    public override void Write(byte[] buffer, int offset, int count) {
        if (_closed) throw new ObjectDisposedException(nameof(GZipWriteStream));
        ArgumentNullException.ThrowIfNull(buffer);
        if (offset < 0 || count < 0 || offset > buffer.Length - count) throw new ArgumentOutOfRangeException(nameof(count));
        if (count == 0) return;
        _crc = OfficeCrc32.Append(_crc, buffer, offset, count);
        _length += count;
        _encoder.Write(buffer, offset, count);
    }
    protected override void Dispose(bool disposing) {
        if (disposing && !_closed) {
            _closed = true;
            try {
                _encoder.Finish();
                new LittleEndianWriter().UInt32(OfficeCrc32.Complete(_crc)).UInt32(unchecked((uint)_length)).WriteTo(_destination);
                _destination.Flush();
            } finally {
                if (!_leaveOpen) _destination.Dispose();
            }
        }
        base.Dispose(disposing);
    }
}
