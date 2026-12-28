#if !OFFICEIMO_CORE_PORTABLE_ZIP
using System.Buffers.Binary;
#endif
using System.IO.Compression;
using System.Text;
using OfficeIMO.Drawing;

#if OFFICEIMO_CORE_PORTABLE_ZIP
namespace OfficeIMO.Core.Internal.Packaging;
#else
namespace OfficeIMO.SharedSource.Packaging;
#endif

/// <summary>A forward-writing ZIP archive (PKWARE APPNOTE 6.3, section 4.3) for newly created packages.</summary>
/// <remarks>
/// <para>Each entry's local header is written when its first bytes arrive, so a destination that fails before any
/// content leaves the caller's own error in charge. On a seekable destination the header's CRC and sizes are filled
/// in afterwards; on a forward-only one the entry carries a data descriptor (general purpose bit 3).</para>
/// <para>ZIP64 extra fields and end records (section 4.5.3 and 4.3.14) are added for values that do not fit in 32
/// bits. An entry's sizes are unknown when its local header is written, so the header leaves room for them: on a
/// forward-only destination it carries a ZIP64 extra field and its data descriptor has 8-byte sizes (section 4.3.9.2);
/// on a seekable one it reserves the same space with a growth hint (header 0xA220, section 4.6), which becomes the
/// ZIP64 extra field when the entry outgrows 32-bit sizes.</para>
/// </remarks>
internal sealed class OfficeZipWriter : IDisposable {
    private const ushort DescriptorFlag = 1 << 3;
    private const ushort Utf8NameFlag = 1 << 11;
    private const ushort Deflated = 8;
    private const ushort Stored = 0;
    private const ushort Version20 = 20;
    private const ushort Version45 = 45;

    private readonly Stream _destination;
    private readonly bool _seekable;
    private readonly long _origin;
    private readonly ushort _dosTime;
    private readonly ushort _dosDate;
    private readonly CountingSink _sink;
    private readonly List<Part> _parts = new();
    private PartStream? _current;
    private long _offset;
    private bool _faulted;
    private bool _closed;

    internal OfficeZipWriter(Stream destination, DateTime modified) {
        _destination = destination;
        _seekable = destination.CanSeek;
        if (_seekable) _origin = destination.Position;
        DateTime time = modified.Year < 1980 ? new DateTime(1980, 1, 1) : modified.Year > 2107 ? new DateTime(2107, 12, 31, 23, 59, 58) : modified;
        _dosTime = (ushort)((time.Hour << 11) | (time.Minute << 5) | (time.Second / 2));
        _dosDate = (ushort)(((time.Year - 1980) << 9) | (time.Month << 5) | time.Day);
        _sink = new CountingSink(this);
    }

    /// <summary>Opens the next entry; dispose the returned stream before opening another.</summary>
    /// <param name="name">The entry name.</param>
    /// <param name="level">The compression level.</param>
    /// <param name="background">Lets a large <see cref="CompressionLevel.Fastest"/> entry compress on the thread pool
    /// while the caller keeps writing; the entry is complete when its stream is disposed. The caller decides whether
    /// the platform allows it.</param>
    internal Stream OpenEntry(string name, CompressionLevel level, bool background = false) {
        if (_closed) throw new ObjectDisposedException(nameof(OfficeZipWriter));
        if (_current != null) throw new InvalidOperationException("Close the previous package entry before opening another.");
        if (_faulted) throw new InvalidOperationException("A package entry failed; the archive cannot take more entries.");
        var part = new Part(name, level);
        if (!_seekable) part.Flags |= DescriptorFlag;
        return _current = new PartStream(this, part, background);
    }

    /// <summary>
    /// Starts an entry opened with <see cref="CompressionLevel.Fastest"/> with <paramref name="bytes"/> in a stored deflate
    /// block, so they can be rewritten in place with <see cref="PatchPrefix"/> after the entry completes. Returns false,
    /// writing nothing, on a forward-only destination or once the entry has content.
    /// </summary>
    internal bool TryWritePatchablePrefix(Stream entry, byte[] bytes, out PatchablePrefix? prefix) {
        prefix = null;
        if (!_seekable || entry is not PartStream stream || !ReferenceEquals(stream, _current) || bytes.Length > ushort.MaxValue) return false;
        return stream.TryWritePatchablePrefix(bytes, out prefix);
    }

    /// <summary>Rewrites a completed entry's patchable prefix with bytes of the same length and updates its CRC-32.</summary>
    internal void PatchPrefix(PatchablePrefix prefix, byte[] bytes) {
        if (_closed || _faulted) throw new InvalidOperationException("The archive can no longer be changed.");
        var part = (Part)prefix.Entry;
        if (bytes.Length != prefix.Length || !_parts.Contains(part)) throw new InvalidOperationException("The prefix must keep its length and belong to a completed entry.");
        Overwrite(prefix.Offset, bytes);
        uint prefixCrc = OfficeCrc32.Complete(OfficeCrc32.Append(OfficeCrc32.Begin(), bytes, 0, bytes.Length));
        part.Crc = OfficeCrc32Combine.Combine(prefixCrc, part.RestCrc, part.RestSize);
        byte[] crc = new byte[4];
        WriteUInt32(crc, 0, part.Crc);
        Overwrite(part.DescriptorOffset >= 0 ? part.DescriptorOffset + 4 : part.HeaderOffset + 14, crc);
    }

    /// <summary>The position and length of an entry's patchable stored prefix.</summary>
    internal sealed class PatchablePrefix {
        internal PatchablePrefix(object entry, long offset, int length) {
            Entry = entry;
            Offset = offset;
            Length = length;
        }

        // The writer's own record of the entry.
        internal object Entry { get; }
        internal long Offset { get; }
        internal int Length { get; }
    }

#if NET8_0_OR_GREATER
    /// <summary>
    /// Deflates the bytes <paramref name="write"/> produces, as a <see cref="CompressionLevel.Fastest"/> entry would be,
    /// without touching an archive, so several parts can be prepared at once and appended in order.
    /// </summary>
    internal static PreparedEntry Prepare(Action<Stream> write) {
        var content = new PreparedContent();
        try {
            using (var stream = new PreparingStream(content)) {
                write(stream);
                stream.Complete();
                return new PreparedEntry(content, stream.Crc, stream.Size);
            }
        } catch {
            content.Release();
            throw;
        }
    }

    /// <summary>
    /// Deflates a part whose first bytes are known only once the rest is written: <paramref name="write"/> produces
    /// everything after the head and then returns the head, or null to give the part up. A short head is stored rather than
    /// compressed.
    /// </summary>
    /// <param name="write">Writes the part.</param>
    /// <param name="background">Lets the thread pool compress while <paramref name="write"/> keeps writing.</param>
    internal static PreparedEntry? PrepareWithHead(Func<Stream, byte[]?> write, bool background) {
        var content = new PreparedContent();
        try {
            using var stream = new PreparingStream(content, background);
            if (write(stream) is not { } head) {
                content.Release();
                return null;
            }
            stream.Complete();
            uint headCrc = OfficeCrc32.Complete(OfficeCrc32.Append(OfficeCrc32.Begin(), head, 0, head.Length));
            // The compressed bytes start on a byte boundary and never refer back into the head.
            content.Head = head.Length <= 1024 ? StoredBlocks(head) : FlushedBlocks(head);
            return new PreparedEntry(content, OfficeCrc32Combine.Combine(headCrc, stream.Crc, stream.Size), stream.Size + head.Length);
        } catch {
            content.Release();
            throw;
        }
    }

    // Non-final compressed blocks up to a byte boundary: what a flush leaves before the stream is finished.
    private static byte[] FlushedBlocks(byte[] bytes) {
        using var blocks = new MemoryStream();
        using var deflate = new DeflateStream(blocks, CompressionLevel.Optimal, leaveOpen: true);
        deflate.Write(bytes, 0, bytes.Length);
        deflate.Flush();
        return blocks.ToArray();
    }

    // Non-final stored blocks (RFC 1951 section 3.2.4) of at most 65,535 bytes each.
    private static byte[] StoredBlocks(byte[] bytes) {
        const int limit = ushort.MaxValue, header = 5;
        byte[] blocks = new byte[bytes.Length + (bytes.Length + limit - 1) / limit * header];
        for (int read = 0, written = 0; read < bytes.Length;) {
            int count = Math.Min(limit, bytes.Length - read);
            BinaryPrimitives.WriteUInt16LittleEndian(blocks.AsSpan(written + 1), (ushort)count);
            BinaryPrimitives.WriteUInt16LittleEndian(blocks.AsSpan(written + 3), (ushort)~count);
            Buffer.BlockCopy(bytes, read, blocks, written + header, count);
            read += count;
            written += header + count;
        }
        return blocks;
    }

    /// <summary>Appends a part that <see cref="Prepare"/> compressed; the entry is the one <see cref="OpenEntry"/> would write.</summary>
    /// <remarks>The entry's buffers go back to the pool, so an entry is written once, unless <paramref name="keep"/> leaves
    /// them with their owner.</remarks>
    internal void WritePrepared(string name, PreparedEntry entry, bool keep = false) {
        if (_closed) throw new ObjectDisposedException(nameof(OfficeZipWriter));
        if (_current != null) throw new InvalidOperationException("Close the previous package entry before opening another.");
        if (_faulted) throw new InvalidOperationException("A package entry failed; the archive cannot take more entries.");
        var part = new Part(name, CompressionLevel.Fastest);
        if (!_seekable) part.Flags |= DescriptorFlag;
        try {
            WriteLocalHeader(part);
            long contentStart = _offset;
            entry.Content.CopyTo(_sink);
            part.Crc = entry.Crc;
            part.Size = entry.Size;
            part.CompressedSize = _offset - contentStart;
        } catch {
            FailPart();
            throw;
        } finally {
            if (!keep) entry.Content.Release();
        }
        CompletePart(part);
    }

    /// <summary>A part deflated away from the archive, with the CRC-32 and size of its uncompressed bytes.</summary>
    internal sealed class PreparedEntry {
        internal PreparedEntry(PreparedContent content, uint crc, long size) {
            Content = content;
            Crc = crc;
            Size = size;
        }

        internal PreparedContent Content { get; }
        internal uint Crc { get; }
        internal long Size { get; }
    }

    /// <summary>
    /// Compressed bytes in pooled chunks below the large object heap threshold. A growing memory stream would copy
    /// every byte on each doubling and leave large arrays behind for each part prepared in parallel.
    /// </summary>
    internal sealed class PreparedContent {
        private const int ChunkLength = 64 * 1024;
        // Chunks kept between saves, taken and returned with one interlocked exchange each. The shared array pool
        // serializes parts prepared on many threads at once on its per-core locks.
        private static readonly byte[]?[] Retained = new byte[]?[32];
        // A save with many parts in flight needs more; the rest are held weakly, so a later full collection can still
        // reclaim them.
        private static readonly WeakReference<byte[]>?[] Shared = new WeakReference<byte[]>?[Math.Min(Environment.ProcessorCount * 8, 256)];
        private readonly List<byte[]> _chunks = new();
        private int _lastUsed = ChunkLength;

        internal long Length { get; private set; }

        /// <summary>Compressed bytes that go in front of the chunks.</summary>
        internal byte[]? Head { get; set; }

        internal void Write(ReadOnlySpan<byte> bytes) {
            Length += bytes.Length;
            while (!bytes.IsEmpty) {
                if (_lastUsed == ChunkLength) {
                    _chunks.Add(RentChunk());
                    _lastUsed = 0;
                }
                int count = Math.Min(bytes.Length, ChunkLength - _lastUsed);
                bytes.Slice(0, count).CopyTo(_chunks[_chunks.Count - 1].AsSpan(_lastUsed));
                _lastUsed += count;
                bytes = bytes.Slice(count);
            }
        }

        internal void CopyTo(Stream destination) {
            if (Head != null) destination.Write(Head, 0, Head.Length);
            for (int i = 0; i < _chunks.Count; i++) {
                destination.Write(_chunks[i], 0, i == _chunks.Count - 1 ? _lastUsed : ChunkLength);
            }
        }

        /// <summary>Returns the chunks to the pool; the content is empty afterwards.</summary>
        internal void Release() {
            foreach (byte[] chunk in _chunks) ReturnChunk(chunk);
            _chunks.Clear();
            Head = null;
            _lastUsed = ChunkLength;
            Length = 0;
        }

        private static byte[] RentChunk() {
            for (int i = 0; i < Retained.Length; i++) {
                if (Volatile.Read(ref Retained[i]) != null && Interlocked.Exchange(ref Retained[i], null) is { } chunk) return chunk;
            }
            for (int i = 0; i < Shared.Length; i++) {
                if (Volatile.Read(ref Shared[i]) != null && Interlocked.Exchange(ref Shared[i], null) is { } weak && weak.TryGetTarget(out byte[]? chunk)) {
                    return chunk;
                }
            }
            return new byte[ChunkLength];
        }

        // A part reads back only the bytes it wrote into its chunks, so a reused chunk needs no clearing.
        private static void ReturnChunk(byte[] chunk) {
            for (int i = 0; i < Retained.Length; i++) {
                if (Volatile.Read(ref Retained[i]) == null && Interlocked.CompareExchange(ref Retained[i], chunk, null) == null) return;
            }
            for (int i = 0; i < Shared.Length; i++) {
                if (Volatile.Read(ref Shared[i]) == null && Interlocked.CompareExchange(ref Shared[i], new WeakReference<byte[]>(chunk), null) == null) return;
            }
        }
    }

    private sealed class PreparingStream(PreparedContent output, bool background = false) : Stream {
        // Parts prepared several at once each encode their regions on their own thread.
        private readonly OfficeDeflateEncoder _encoder = new(new ContentSink(output), background);
        private bool _completed;

        internal uint Crc => _encoder.Crc;
        internal long Size => _encoder.Size;

        public override void Write(byte[] buffer, int offset, int count) {
            ValidateBufferArguments(buffer, offset, count);
            Write(new ReadOnlySpan<byte>(buffer, offset, count));
        }

        public override void Write(ReadOnlySpan<byte> buffer) {
            if (_completed) throw new ObjectDisposedException(nameof(PreparingStream));
            _encoder.Write(buffer);
        }

        internal void Complete() {
            if (_completed) return;
            _completed = true;
            _encoder.Finish();
        }

        protected override void Dispose(bool disposing) {
            if (disposing) _encoder.Dispose();
            base.Dispose(disposing);
        }

        public override void Flush() { }
        public override bool CanRead => false;
        public override bool CanSeek => false;
        public override bool CanWrite => !_completed;
        public override long Length => throw new NotSupportedException();
        public override long Position { get => throw new NotSupportedException(); set => throw new NotSupportedException(); }
        public override int Read(byte[] buffer, int offset, int count) => throw new NotSupportedException();
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
    }

    /// <summary>Receives the encoder's output for a prepared part.</summary>
    private sealed class ContentSink(PreparedContent content) : Stream {
        public override void Write(byte[] buffer, int offset, int count) => content.Write(new ReadOnlySpan<byte>(buffer, offset, count));
        public override void Write(ReadOnlySpan<byte> buffer) => content.Write(buffer);
        public override void Flush() { }
        public override bool CanRead => false;
        public override bool CanSeek => false;
        public override bool CanWrite => true;
        public override long Length => content.Length;
        public override long Position { get => content.Length; set => throw new NotSupportedException(); }
        public override int Read(byte[] buffer, int offset, int count) => throw new NotSupportedException();
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
    }

#endif

    /// <summary>
    /// Appends a member exactly as another archive stored it: the compressed bytes, method, CRC-32 and sizes are
    /// copied, and the header records <paramref name="dosTime"/> and <paramref name="dosDate"/> as the source did.
    /// </summary>
    /// <remarks>Nothing is inflated, recompressed or hashed: the copy is only as sound as the member it came from, so
    /// a copy is no check of the payload against its CRC. The CRC and sizes are known up front, so the local header
    /// carries them and no data descriptor follows, even on a forward-only destination.</remarks>
    internal void WriteStored(string name, ushort method, ushort deflateOption, ushort dosTime, ushort dosDate, uint crc, long size, byte[] compressed, int offset, int count) {
        if (_closed) throw new ObjectDisposedException(nameof(OfficeZipWriter));
        if (_current != null) throw new InvalidOperationException("Close the previous package entry before opening another.");
        if (_faulted) throw new InvalidOperationException("A package entry failed; the archive cannot take more entries.");
        if (method != Stored && method != Deflated) throw new ArgumentOutOfRangeException(nameof(method));
        var part = new Part(name, method == Stored ? CompressionLevel.NoCompression : CompressionLevel.Optimal) {
            DosTime = dosTime,
            DosDate = dosDate
        };
        part.Flags = (ushort)((part.Flags & Utf8NameFlag) | (method == Deflated ? deflateOption & 0x0006 : 0));
        part.Crc = crc;
        part.Size = size;
        part.CompressedSize = count;
        // The sizes are known, so the local header carries them, in a ZIP64 extra field when they need 64 bits.
        part.HeaderComplete = true;
        try {
            WriteLocalHeader(part);
            _sink.Write(compressed, offset, count);
        } catch {
            FailPart();
            throw;
        }
        CompletePart(part);
    }

    /// <summary>Writes the central directory once every entry has completed. A faulted archive stays unfinished.</summary>
    public void Dispose() {
        if (_closed) return;
        _closed = true;
        if (_current != null || _faulted) return;
        long directoryStart = _offset;
        using var directory = new MemoryStream(64 + _parts.Count * 80);
        foreach (Part part in _parts) WriteCentralHeader(directory, part);
        WriteEnd(directory, directoryStart, directory.Length);
        _sink.Write(directory.GetBuffer(), 0, checked((int)directory.Length));
    }

    private void WriteLocalHeader(Part part) {
        part.HeaderOffset = _offset;
        // Section 4.5.3: a local ZIP64 extra field holds both sizes, and the 32-bit fields then read 0xFFFFFFFF.
        // An entry written with a data descriptor keeps zeros there and gives its sizes in the descriptor.
        part.LocalZip64 = part.HeaderComplete ? part.NeedsZip64Sizes : (part.Flags & DescriptorFlag) != 0;
        bool reserve = !part.HeaderComplete && !part.LocalZip64;
        int extraLength = part.LocalZip64 || reserve ? Zip64LocalExtraLength : 0;
        byte[] header = new byte[30 + part.Name.Length + extraLength];
        WriteUInt32(header, 0, 0x0403_4B50);
        WriteUInt16(header, 4, part.LocalZip64 ? Version45 : Version20);
        WriteUInt16(header, 6, part.Flags);
        WriteUInt16(header, 8, part.Method);
        WriteUInt16(header, 10, part.DosTime ?? _dosTime);
        WriteUInt16(header, 12, part.DosDate ?? _dosDate);
        if (part.HeaderComplete) WriteUInt32(header, 14, part.Crc);
        if (part.LocalZip64) {
            WriteUInt32(header, 18, uint.MaxValue);
            WriteUInt32(header, 22, uint.MaxValue);
        } else if (part.HeaderComplete) {
            WriteUInt32(header, 18, (uint)part.CompressedSize);
            WriteUInt32(header, 22, (uint)part.Size);
        }
        // Otherwise CRC-32 and both sizes (offsets 14-25) stay zero until the entry completes.
        WriteUInt16(header, 26, checked((ushort)part.Name.Length));
        WriteUInt16(header, 28, (ushort)extraLength);
        part.Name.CopyTo(header, 30);
        int extraOffset = 30 + part.Name.Length;
        if (part.LocalZip64) {
            WriteLocalZip64Extra(header, extraOffset, part.HeaderComplete ? part : null);
        } else if (reserve) {
            // Growth hint: its signature, the padding length, then that many zero bytes.
            WriteUInt16(header, extraOffset, 0xA220);
            WriteUInt16(header, extraOffset + 2, Zip64LocalExtraLength - 4);
            WriteUInt16(header, extraOffset + 4, 0xA028);
            WriteUInt16(header, extraOffset + 6, Zip64LocalExtraLength - 8);
        }
        _sink.Write(header, 0, header.Length);
    }

    private const int Zip64LocalExtraLength = 20;

    /// <summary>Writes a local ZIP64 extra field with <paramref name="sizes"/>' sizes, or zeros when they follow in a descriptor.</summary>
    private static void WriteLocalZip64Extra(byte[] output, int offset, Part? sizes) {
        WriteUInt16(output, offset, 0x0001);
        WriteUInt16(output, offset + 2, Zip64LocalExtraLength - 4);
        WriteUInt64(output, offset + 4, sizes == null ? 0 : (ulong)sizes.Size);
        WriteUInt64(output, offset + 12, sizes == null ? 0 : (ulong)sizes.CompressedSize);
    }

    private void CompletePart(Part part) {
        _current = null;
        bool large = part.NeedsZip64Sizes;
        if ((part.Flags & DescriptorFlag) != 0) {
            part.DescriptorOffset = _offset;
            // Section 4.3.9.2: the local header has a ZIP64 extra field, so a reader takes 8-byte sizes.
            byte[] descriptor = new byte[24];
            WriteUInt32(descriptor, 0, 0x0807_4B50);
            WriteUInt32(descriptor, 4, part.Crc);
            WriteUInt64(descriptor, 8, (ulong)part.CompressedSize);
            WriteUInt64(descriptor, 16, (ulong)part.Size);
            _sink.Write(descriptor, 0, descriptor.Length);
        } else if (!part.HeaderComplete && large) {
            // The reserved growth hint becomes the ZIP64 extra field (section 4.5.3), so the local header stays complete.
            part.LocalZip64 = true;
            int nameLength = part.Name.Length;
            byte[] header = new byte[26 + nameLength + Zip64LocalExtraLength];
            WriteUInt16(header, 0, Version45);
            WriteUInt16(header, 2, part.Flags);
            WriteUInt16(header, 4, part.Method);
            WriteUInt16(header, 6, part.DosTime ?? _dosTime);
            WriteUInt16(header, 8, part.DosDate ?? _dosDate);
            WriteUInt32(header, 10, part.Crc);
            WriteUInt32(header, 14, uint.MaxValue);
            WriteUInt32(header, 18, uint.MaxValue);
            WriteUInt16(header, 22, checked((ushort)nameLength));
            WriteUInt16(header, 24, Zip64LocalExtraLength);
            part.Name.CopyTo(header, 26);
            WriteLocalZip64Extra(header, 26 + nameLength, part);
            Overwrite(part.HeaderOffset + 4, header);
        } else if (!part.HeaderComplete) {
            byte[] crcAndSizes = new byte[12];
            WriteUInt32(crcAndSizes, 0, part.Crc);
            WriteUInt32(crcAndSizes, 4, (uint)part.CompressedSize);
            WriteUInt32(crcAndSizes, 8, (uint)part.Size);
            Overwrite(part.HeaderOffset + 14, crcAndSizes);
        }
        _parts.Add(part);
    }

    private void FailPart() {
        _current = null;
        _faulted = true;
    }

    private void Overwrite(long offset, byte[] bytes) {
        _destination.Seek(_origin + offset, SeekOrigin.Begin);
        _destination.Write(bytes, 0, bytes.Length);
        _destination.Seek(_origin + _offset, SeekOrigin.Begin);
    }

    private void WriteCentralHeader(MemoryStream directory, Part part) {
        bool largeSizes = part.NeedsZip64Sizes;
        bool largeOffset = part.HeaderOffset >= uint.MaxValue;
        int zip64Length = (largeSizes ? 16 : 0) + (largeOffset ? 8 : 0);
        int extraLength = zip64Length == 0 ? 0 : 4 + zip64Length;
        byte[] header = new byte[46 + part.Name.Length + extraLength];
        WriteUInt32(header, 0, 0x0201_4B50);
        WriteUInt16(header, 4, Version45);
        WriteUInt16(header, 6, zip64Length == 0 && !part.LocalZip64 ? Version20 : Version45);
        WriteUInt16(header, 8, part.Flags);
        WriteUInt16(header, 10, part.Method);
        WriteUInt16(header, 12, part.DosTime ?? _dosTime);
        WriteUInt16(header, 14, part.DosDate ?? _dosDate);
        WriteUInt32(header, 16, part.Crc);
        WriteUInt32(header, 20, largeSizes ? uint.MaxValue : (uint)part.CompressedSize);
        WriteUInt32(header, 24, largeSizes ? uint.MaxValue : (uint)part.Size);
        WriteUInt16(header, 28, checked((ushort)part.Name.Length));
        WriteUInt16(header, 30, checked((ushort)extraLength));
        // Comment length, disk number, internal and external attributes (32-41) stay zero.
        WriteUInt32(header, 42, largeOffset ? uint.MaxValue : (uint)part.HeaderOffset);
        part.Name.CopyTo(header, 46);
        if (zip64Length != 0) {
            int extraOffset = 46 + part.Name.Length;
            WriteUInt16(header, extraOffset, 0x0001);
            WriteUInt16(header, extraOffset + 2, (ushort)zip64Length);
            int field = 4;
            // Section 4.5.3: only the fields set to 0xFFFFFFFF appear, in this order.
            if (largeSizes) {
                WriteUInt64(header, extraOffset + field, (ulong)part.Size);
                WriteUInt64(header, extraOffset + field + 8, (ulong)part.CompressedSize);
                field += 16;
            }
            if (largeOffset) WriteUInt64(header, extraOffset + field, (ulong)part.HeaderOffset);
        }
        directory.Write(header, 0, header.Length);
    }

    private void WriteEnd(MemoryStream directory, long directoryStart, long directoryLength) {
        int count = _parts.Count;
        bool zip64 = count >= ushort.MaxValue || directoryStart >= uint.MaxValue || directoryLength >= uint.MaxValue;
        if (zip64) {
            long recordOffset = directoryStart + directoryLength;
            byte[] record = new byte[56 + 20];
            WriteUInt32(record, 0, 0x0606_4B50);
            WriteUInt64(record, 4, 56 - 12);
            WriteUInt16(record, 12, Version45);
            WriteUInt16(record, 14, Version45);
            WriteUInt64(record, 24, (ulong)count);
            WriteUInt64(record, 32, (ulong)count);
            WriteUInt64(record, 40, (ulong)directoryLength);
            WriteUInt64(record, 48, (ulong)directoryStart);
            // Locator: disk with the ZIP64 end record, its offset, total disks.
            WriteUInt32(record, 56, 0x0706_4B50);
            WriteUInt64(record, 64, (ulong)recordOffset);
            WriteUInt32(record, 72, 1);
            directory.Write(record, 0, record.Length);
        }
        byte[] end = new byte[22];
        ushort entries = (ushort)Math.Min(count, ushort.MaxValue);
        WriteUInt32(end, 0, 0x0605_4B50);
        WriteUInt16(end, 8, entries);
        WriteUInt16(end, 10, entries);
        WriteUInt32(end, 12, directoryLength >= uint.MaxValue ? uint.MaxValue : (uint)directoryLength);
        WriteUInt32(end, 16, directoryStart >= uint.MaxValue ? uint.MaxValue : (uint)directoryStart);
        directory.Write(end, 0, end.Length);
    }

    private sealed class Part {
        internal Part(string name, CompressionLevel level) {
            Name = Encoding.UTF8.GetBytes(name);
            Level = level;
            Method = level == CompressionLevel.NoCompression ? Stored : Deflated;
            // Bits 1-2 record the deflate option; bit 11 marks a UTF-8 name.
            Flags = level switch {
                CompressionLevel.Fastest => 0x0006,
#if NET6_0_OR_GREATER
                CompressionLevel.SmallestSize => 0x0002,
#endif
                _ => 0
            };
            if (Name.Length != name.Length) Flags |= Utf8NameFlag;
        }

        internal byte[] Name { get; }
        internal CompressionLevel Level { get; }
        internal ushort Method { get; }
        internal ushort Flags { get; set; }
        internal ushort? DosTime { get; set; }
        internal ushort? DosDate { get; set; }
        internal long HeaderOffset { get; set; } = -1;
        internal uint Crc { get; set; }
        // With a patchable prefix: the CRC-32 and length of the content after it, and where a data descriptor starts.
        internal uint RestCrc { get; set; }
        internal long RestSize { get; set; }
        internal long DescriptorOffset { get; set; } = -1;
        internal long CompressedSize { get; set; }
        internal long Size { get; set; }
        // The local header was written with the CRC and sizes, so completing the entry changes nothing.
        internal bool HeaderComplete { get; set; }
        // The local header carries a ZIP64 extra field.
        internal bool LocalZip64 { get; set; }
        internal bool NeedsZip64Sizes => Size >= uint.MaxValue || CompressedSize >= uint.MaxValue;
    }

    /// <summary>Forwards to the destination and advances the archive offset, so offsets stay exact on forward-only outputs.</summary>
    private static void WriteUInt16(byte[] output, int offset, ushort value) {
#if !OFFICEIMO_CORE_PORTABLE_ZIP
        BinaryPrimitives.WriteUInt16LittleEndian(output.AsSpan(offset), value);
#else
        output[offset] = (byte)value;
        output[offset + 1] = (byte)(value >> 8);
#endif
    }

    private static void WriteUInt32(byte[] output, int offset, uint value) {
#if !OFFICEIMO_CORE_PORTABLE_ZIP
        BinaryPrimitives.WriteUInt32LittleEndian(output.AsSpan(offset), value);
#else
        WriteUInt16(output, offset, (ushort)value);
        WriteUInt16(output, offset + 2, (ushort)(value >> 16));
#endif
    }

    private static void WriteUInt64(byte[] output, int offset, ulong value) {
#if !OFFICEIMO_CORE_PORTABLE_ZIP
        BinaryPrimitives.WriteUInt64LittleEndian(output.AsSpan(offset), value);
#else
        WriteUInt32(output, offset, (uint)value);
        WriteUInt32(output, offset + 4, (uint)(value >> 32));
#endif
    }

    private sealed class CountingSink(OfficeZipWriter owner) : Stream {
        public override void Write(byte[] buffer, int offset, int count) {
            owner._destination.Write(buffer, offset, count);
            owner._offset += count;
        }
#if NET8_0_OR_GREATER
        public override void Write(ReadOnlySpan<byte> buffer) {
            owner._destination.Write(buffer);
            owner._offset += buffer.Length;
        }
#endif
        public override void Flush() => owner._destination.Flush();
        public override bool CanRead => false;
        public override bool CanSeek => false;
        public override bool CanWrite => true;
        public override long Length => throw new NotSupportedException();
        public override long Position { get => throw new NotSupportedException(); set => throw new NotSupportedException(); }
        public override int Read(byte[] buffer, int offset, int count) => throw new NotSupportedException();
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
    }

    /// <summary>Hashes and compresses one entry as it is written; dispose completes it.</summary>
    /// <remarks>The owned encoder hashes what it compresses, on the threads that compress it.</remarks>
    private sealed class PartStream(OfficeZipWriter owner, Part part, bool background) : Stream {
#if !OFFICEIMO_CORE_PORTABLE_ZIP
        private OfficeDeflateEncoder? _encoder;
#endif
        private DeflateStream? _deflate;
        private uint _crc = OfficeCrc32.Begin();
        private long _size;
        private long _contentStart;
        private bool _failed;
        private bool _disposed;
#if !OFFICEIMO_CORE_PORTABLE_ZIP
        private uint _prefixCrc;
        private int _prefixLength = -1;
#endif

        internal bool TryWritePatchablePrefix(byte[] bytes, out PatchablePrefix? prefix) {
            prefix = null;
#if !OFFICEIMO_CORE_PORTABLE_ZIP
            if (_disposed || _failed || part.HeaderOffset >= 0 || part.Level != CompressionLevel.Fastest) return false;
            try {
                owner.WriteLocalHeader(part);
                _contentStart = owner._offset;
                // A non-final stored block (RFC 1951 section 3.2.4): its bytes appear unchanged in the entry.
                byte[] header = new byte[5];
                header[1] = (byte)bytes.Length;
                header[2] = (byte)(bytes.Length >> 8);
                header[3] = (byte)~header[1];
                header[4] = (byte)~header[2];
                owner._sink.Write(header, 0, header.Length);
                long offset = owner._offset;
                owner._sink.Write(bytes, 0, bytes.Length);
                _prefixCrc = OfficeCrc32.Complete(OfficeCrc32.Append(OfficeCrc32.Begin(), bytes, 0, bytes.Length));
                _prefixLength = bytes.Length;
                // The encoder continues byte-aligned after the stored block and never refers back into it.
                _encoder = new OfficeDeflateEncoder(owner._sink, background);
                prefix = new PatchablePrefix(part, offset, bytes.Length);
                return true;
            } catch {
                _failed = true;
                throw;
            }
#else
            return false;
#endif
        }

#if NET8_0_OR_GREATER
        public override void Write(byte[] buffer, int offset, int count) {
            ValidateBufferArguments(buffer, offset, count);
            Write(new ReadOnlySpan<byte>(buffer, offset, count));
        }

        public override void Write(ReadOnlySpan<byte> buffer) {
            if (_disposed) throw new ObjectDisposedException(nameof(PartStream));
            try {
                Start();
                if (_encoder != null) {
                    _encoder.Write(buffer);
                    return;
                }
                _crc = OfficeCrc32.Append(_crc, buffer);
                _size += buffer.Length;
                if (_deflate != null) _deflate.Write(buffer);
                else owner._sink.Write(buffer);
            } catch {
                _failed = true;
                throw;
            }
        }
#else
        public override void Write(byte[] buffer, int offset, int count) {
            if (buffer == null) throw new ArgumentNullException(nameof(buffer));
            if (offset < 0 || count < 0 || offset > buffer.Length - count) throw new ArgumentOutOfRangeException(nameof(offset));
            if (_disposed) throw new ObjectDisposedException(nameof(PartStream));
            try {
                Start();
#if !OFFICEIMO_CORE_PORTABLE_ZIP
                if (_encoder != null) {
                    _encoder.Write(new ReadOnlySpan<byte>(buffer, offset, count));
                    return;
                }
#endif
                _crc = OfficeCrc32.Append(_crc, buffer, offset, count);
                _size += count;
                if (_deflate != null) _deflate.Write(buffer, offset, count);
                else owner._sink.Write(buffer, offset, count);
            } catch {
                _failed = true;
                throw;
            }
        }
#endif

        private void Start() {
            if (part.HeaderOffset >= 0) return;
            owner.WriteLocalHeader(part);
            _contentStart = owner._offset;
            if (part.Method == Stored) return;
#if !OFFICEIMO_CORE_PORTABLE_ZIP
            if (part.Level == CompressionLevel.Fastest) {
                _encoder = new OfficeDeflateEncoder(owner._sink, background);
                return;
            }
#else
            _ = background;
#endif
            _deflate = new DeflateStream(owner._sink, part.Level, leaveOpen: true);
        }

        protected override void Dispose(bool disposing) {
            if (_disposed) return;
            _disposed = true;
            try {
                if (!disposing) return;
                if (_failed) { owner.FailPart(); return; }
                try {
                    Start();
#if !OFFICEIMO_CORE_PORTABLE_ZIP
                    _encoder?.Finish();
#endif
                    _deflate?.Dispose();
#if OFFICEIMO_CORE_PORTABLE_ZIP
                    if (_deflate != null && owner._offset == _contentStart) {
                        // Framework DeflateStream can omit the final block when it receives no input.
                        owner._sink.WriteByte(0x03);
                        owner._sink.WriteByte(0x00);
                    }
#endif
                } catch {
                    owner.FailPart();
                    throw;
                }
#if !OFFICEIMO_CORE_PORTABLE_ZIP
                part.Crc = _encoder?.Crc ?? OfficeCrc32.Complete(_crc);
                part.Size = _encoder?.Size ?? _size;
                if (_prefixLength >= 0) {
                    part.RestCrc = part.Crc;
                    part.RestSize = part.Size;
                    part.Crc = OfficeCrc32Combine.Combine(_prefixCrc, part.RestCrc, part.RestSize);
                    part.Size += _prefixLength;
                }
#else
                part.Crc = OfficeCrc32.Complete(_crc);
                part.Size = _size;
#endif
                part.CompressedSize = owner._offset - _contentStart;
                owner.CompletePart(part);
            } finally {
#if !OFFICEIMO_CORE_PORTABLE_ZIP
                _encoder?.Dispose();
#endif
                base.Dispose(disposing);
            }
        }

        public override void Flush() { }
        public override bool CanRead => false;
        public override bool CanSeek => false;
        public override bool CanWrite => !_disposed;
        public override long Length => throw new NotSupportedException();
        public override long Position { get => throw new NotSupportedException(); set => throw new NotSupportedException(); }
        public override int Read(byte[] buffer, int offset, int count) => throw new NotSupportedException();
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
    }
}
