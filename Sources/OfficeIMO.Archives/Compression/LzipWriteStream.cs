using OfficeIMO.Archives.SevenZip;
using OfficeIMO.Drawing;

namespace OfficeIMO.Archives.Compression;

/// <summary>Writes one lzip version 1 member: header, an LZMA stream ending with the end-of-stream marker, and the
/// CRC-32, data size and member size trailer. Nothing is seeked or spooled.</summary>
internal sealed class LzipWriteStream : CompressionWriteStream {
    private const int HeaderBytes = 6;
    private const int TrailerBytes = 20;
    private readonly CountingWriteStream _output;
    private readonly CancellationToken _token;
    private readonly byte[] _input;
    private LzmaArchiveEncoder? _encoder;
    private int _buffered;
    private long _plainBytes;
    private uint _crc = OfficeCrc32.Begin();

    internal LzipWriteStream(Stream destination, bool leaveOpen, ArchiveCompressionLevel level, CancellationToken token = default)
        : base("lzip", destination, leaveOpen) {
        _token = token;
        _token.ThrowIfCancellationRequested();
        _encoder = new LzmaArchiveEncoder(level, lzma1: true);
        _input = new byte[_encoder.ChunkBytes];
        _output = new CountingWriteStream(destination);
        // The encoder's dictionaries are powers of two from 64 KiB to 64 MiB, so the coded size is just the exponent.
        int log = 0;
        for (int bytes = _encoder.DictionaryBytes; bytes > 1; bytes >>= 1) log++;
        _output.Write(new byte[] { (byte)'L', (byte)'Z', (byte)'I', (byte)'P', 1, (byte)log }, 0, HeaderBytes);
    }

    protected override void WriteCore(byte[] buffer, int offset, int count) {
        while (count > 0) {
            _token.ThrowIfCancellationRequested();
            int take = Math.Min(count, _input.Length - _buffered);
            Buffer.BlockCopy(buffer, offset, _input, _buffered, take);
            _buffered += take;
            offset += take;
            count -= take;
            if (_buffered == _input.Length) WriteChunk();
        }
    }

    protected override void FinishCore() {
        _token.ThrowIfCancellationRequested();
        if (_buffered != 0) WriteChunk();
        _encoder!.Finish(_output, endMarker: true);
        var trailer = new byte[TrailerBytes];
        ArchiveLittleEndian.Write32(trailer, 0, OfficeCrc32.Complete(_crc));
        ArchiveLittleEndian.Write64(trailer, 4, (ulong)_plainBytes);
        ArchiveLittleEndian.Write64(trailer, 12, (ulong)checked(_output.Written + TrailerBytes));
        _output.Write(trailer, 0, trailer.Length);
    }

    private void WriteChunk() {
        _plainBytes = checked(_plainBytes + _buffered);
        _crc = OfficeCrc32.Append(_crc, _input, 0, _buffered);
        _encoder!.WriteChunk(_output, _input, _buffered, _token);
        _buffered = 0;
    }

    protected override void Release(bool completed) {
        _encoder?.Dispose();
        _encoder = null;
    }
}
