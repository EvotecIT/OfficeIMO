using System.Security.Cryptography;
using OfficeIMO.Archives.Compression;

namespace OfficeIMO.Archives;

/// <summary>The SHA-1 checksum that names one resource.</summary>
internal readonly record struct WimHash(ulong First, ulong Second, uint Third) {
    internal const int Length = 20;
    internal bool IsZero => this == default;
    internal static WimHash Read(byte[] data, int offset) => new(ArchiveLittleEndian.Read64(data, offset),
        ArchiveLittleEndian.Read64(data, offset + 8), ArchiveLittleEndian.Read32(data, offset + 16));
}

/// <summary>One stored or chunk-compressed byte range. Resources without a recorded checksum have none to verify.</summary>
internal sealed record WimResource(long Offset, long PackedSize, long Size, bool Compressed, WimHash? Hash);

/// <summary>Decodes resources one chunk at a time and checks their SHA-1. Callers admit the size first.</summary>
internal sealed class WimResourceReader {
    internal const int LzxChunk = 32768;
    private const int TableWindow = 8192;
    private readonly PackageArchiveIndex _index;
    private readonly int _chunkSize;
    private readonly byte[] _table = new byte[TableWindow];
    private byte[]? _input, _output;
    private XpressHuffmanDecoder? _xpress;
    private OfficeLzxDecoder? _lzx;

    internal WimResourceReader(PackageArchiveIndex index, ArchiveCompression compression, int chunkSize) {
        _index = index; Compression = compression; _chunkSize = chunkSize;
    }

    internal ArchiveCompression Compression { get; }

    internal void Copy(WimResource resource, Stream destination, CancellationToken token) {
        using var sha = IncrementalHash.CreateHash(HashAlgorithmName.SHA1);
        _input ??= new byte[_chunkSize];
        if (resource.Compressed) CopyChunks(resource, destination, sha, token);
        else {
            _index.Position = resource.Offset;
            for (long remaining = resource.Size; remaining > 0;) {
                int count = (int)Math.Min(_input.Length, remaining);
                _index.Fill(_input, count, token);
                sha.AppendData(_input, 0, count);
                destination.Write(_input, 0, count);
                remaining -= count;
            }
        }
        if (resource.Hash is { } expected && WimHash.Read(sha.GetHashAndReset(), 0) != expected)
            throw _index.Corrupt(resource.Offset, "a resource matching its SHA-1 checksum");
    }

    private void CopyChunks(WimResource resource, Stream destination, IncrementalHash sha, CancellationToken token) {
        long chunks = (resource.Size - 1) / _chunkSize + 1;
        int entrySize = resource.Size > uint.MaxValue ? 8 : 4;
        // The table lists where every chunk but the first starts, relative to the end of the table.
        long tableSize = (chunks - 1) * entrySize, dataSize = resource.PackedSize - tableSize, start = 0;
        if (dataSize <= 0) throw _index.Corrupt(resource.Offset, "a chunk table within its resource");
        for (long chunk = 0; chunk < chunks; chunk++) {
            token.ThrowIfCancellationRequested();
            long end = dataSize;
            if (chunk != chunks - 1) {
                long entry = chunk * entrySize;
                int slot = (int)(entry % TableWindow);
                if (slot == 0) {
                    _index.Position = resource.Offset + entry;
                    _index.Fill(_table, (int)Math.Min(TableWindow, tableSize - entry), token);
                }
                end = entrySize == 4 ? ArchiveLittleEndian.Read32(_table, slot) : (long)ArchiveLittleEndian.Read64(_table, slot);
            }
            int size = (int)Math.Min(_chunkSize, resource.Size - chunk * _chunkSize);
            long offset = resource.Offset + tableSize + start, packed = end - start;
            if (end > dataSize || packed <= 0 || packed > size) throw _index.Corrupt(offset, "a chunk no larger than its content");
            _index.Position = offset;
            _index.Fill(_input!, (int)packed, token);
            // A chunk that does not shrink is stored as it is.
            byte[] content = packed == size ? _input! : Decode((int)packed, size, offset, token);
            sha.AppendData(content, 0, size);
            destination.Write(content, 0, size);
            start = end;
        }
    }

    private byte[] Decode(int packed, int size, long offset, CancellationToken token) {
        if (Compression == ArchiveCompression.Xpress) {
            _xpress ??= new XpressHuffmanDecoder();
            _output ??= new byte[_chunkSize];
            return _xpress.TryDecode(_input!, packed, _output, size) ? _output
                : throw _index.Corrupt(offset, "a complete XPRESS chunk");
        }
        _lzx ??= OfficeLzxDecoder.ForWimChunks();
        try {
            return _lzx.DecodeWimChunk(_input!, packed, size, token);
        } catch (OfficeLzxException error) {
            throw ArchiveCorruption.Create(WimArchiveDirectory.FormatName, offset, "a complete LZX chunk", error);
        }
    }
}
