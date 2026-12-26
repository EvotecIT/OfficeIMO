using System.Buffers.Binary;

namespace OfficeIMO.Email.Store;

/// <summary>Reads bounded byte ranges of an NSF file and builds the errors shared by the NSF parsers.</summary>
internal sealed class NsfSource {
    private const int IndexingPasses = 64;
    private const long IndexingAllowance = 64L * 1024 * 1024;

    private readonly Stream _stream;
    private long _indexingBytes = long.MaxValue;

    internal NsfSource(Stream stream) {
        _stream = stream;
        Length = stream.Length;
    }

    internal long Length { get; }

    /// <summary>Bounds the bytes used until the returned scope ends to a multiple of the file size.</summary>
    /// <remarks>Entries of a damaged index can all point at the same large record.</remarks>
    internal IDisposable BeginIndexing() {
        _indexingBytes = Length > (long.MaxValue - IndexingAllowance) / IndexingPasses
            ? long.MaxValue - 1 : Length * IndexingPasses + IndexingAllowance;
        return new IndexingScope(this);
    }

    internal byte[] Read(long offset, int count, CancellationToken cancellationToken) {
        if (count < 0 || offset < 0 || offset > Length - count) throw Invalid("A record lies outside the file.");
        var result = new byte[count];
        Read(offset, result, count, cancellationToken);
        return result;
    }

    internal void Read(long offset, byte[] buffer, int count, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        if (offset < 0 || offset > Length - count) throw Invalid("A record lies outside the file.");
        Charge(count);
        _stream.Position = offset;
        int total = 0;
        while (total < count) {
            int read = _stream.Read(buffer, total, count - total);
            if (read == 0) throw Invalid("A record ends before its declared size.");
            total += read;
        }
    }

    /// <summary>Counts bytes that are used again without reading the file.</summary>
    internal void Charge(int count) {
        if (_indexingBytes != long.MaxValue && (_indexingBytes -= count) < 0)
            throw Invalid("The note index refers to the same data too often.");
    }

    internal static ushort UInt16(byte[] bytes, int offset) => BinaryPrimitives.ReadUInt16LittleEndian(bytes.AsSpan(offset, 2));
    internal static uint UInt32(byte[] bytes, int offset) => BinaryPrimitives.ReadUInt32LittleEndian(bytes.AsSpan(offset, 4));

    internal static InvalidDataException Invalid(string detail) =>
        new InvalidDataException("The NSF database cannot be read. " + detail);

    private sealed class IndexingScope : IDisposable {
        private readonly NsfSource _owner;
        internal IndexingScope(NsfSource owner) => _owner = owner;
        public void Dispose() => _owner._indexingBytes = long.MaxValue;
    }
}
