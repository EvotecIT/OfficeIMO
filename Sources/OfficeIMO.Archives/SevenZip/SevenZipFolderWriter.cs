using OfficeIMO.Archives.Compression;
using OfficeIMO.Drawing;

namespace OfficeIMO.Archives.SevenZip;

/// <summary>Codes files into consecutive 7z folders. Files join the open folder until <see cref="CloseFolder"/> ends it;
/// each folder starts with an empty dictionary, its own branch filter and, with a key, its own AES stream.</summary>
internal sealed class SevenZipFolderWriter : IDisposable {
    private readonly ArchiveSpillStream _payloads;
    private readonly LzmaArchiveEncoder? _encoder;
    private readonly ArchiveBranchFilter _branch;
    private readonly SevenZipAesWriterKey? _key;
    private readonly CancellationToken _token;
    private readonly byte[] _chunk;
    private readonly byte[] _input;
    private readonly List<SevenZipWriterHeader.Folder> _folders = new();
    private SevenZipAesWriteStream? _cipher;
    private BranchFilter? _filter;
    private Stream _target;
    private int _buffered;
    private int _files;
    private long _start;

    internal SevenZipFolderWriter(ArchiveSpillStream payloads, LzmaArchiveEncoder? encoder, ArchiveBranchFilter branch,
        SevenZipAesWriterKey? key, CancellationToken token) {
        _payloads = payloads;
        _encoder = encoder;
        _branch = branch;
        _key = key;
        _token = token;
        _target = payloads;
        _chunk = new byte[encoder?.ChunkBytes ?? 64 * 1024];
        // The filter can hold back a partial instruction or emit several runs per read, so it can't work in place.
        _input = branch == ArchiveBranchFilter.None ? _chunk : new byte[64 * 1024];
    }

    /// <summary>The folders closed so far.</summary>
    internal IReadOnlyList<SevenZipWriterHeader.Folder> Folders => _folders;

    /// <summary>Uncompressed bytes in the open folder.</summary>
    internal long Size { get; private set; }

    /// <summary>Adds one file to the open folder. An empty file has no data and joins no folder.</summary>
    internal (long Size, uint Crc) Add(Stream source) {
        long length = 0;
        uint crc = OfficeCrc32.Begin();
        while (true) {
            _token.ThrowIfCancellationRequested();
            int offset = _branch == ArchiveBranchFilter.None ? _buffered : 0;
            int count = source.Read(_input, offset, _input.Length - offset);
            if (count == 0) break;
            if (length == 0 && _files++ == 0) Open();
            length += count;
            crc = OfficeCrc32.Append(crc, _input, offset, count);
            if (_filter != null) _filter.Write(_input, offset, count);
            else if (_encoder == null) _target.Write(_input, offset, count);
            else {
                _buffered += count;
                if (_buffered == _chunk.Length) WriteChunk();
            }
        }
        Size += length;
        return (length, OfficeCrc32.Complete(crc));
    }

    /// <summary>Completes the open folder, if it holds any file.</summary>
    internal void CloseFolder() {
        if (_files == 0) return;
        _filter?.Finish();
        _filter = null;
        if (_encoder != null) {
            if (_buffered != 0) WriteChunk();
            _encoder.Finish(_target);
        }
        SevenZipWriterHeader.Encryption? aes = null;
        if (_cipher != null) {
            _cipher.Finish();
            aes = new SevenZipWriterHeader.Encryption(_cipher.Properties, _cipher.LogicalLength);
            _cipher.Dispose();
            _cipher = null;
        }
        _target = _payloads;
        _folders.Add(new SevenZipWriterHeader.Folder(_files, Size, _payloads.Length - _start, aes));
        _files = 0;
        Size = 0;
    }

    public void Dispose() => _cipher?.Dispose();

    /// <summary>Starts a folder once its first bytes have been read, at the start of the buffer.</summary>
    private void Open() {
        _start = _payloads.Length;
        if (_key != null) _target = _cipher = _key.Open(_payloads);
        if (_branch != ArchiveBranchFilter.None)
            _filter = new BranchFilter(_branch, 0, _encoder == null ? _target.Write : Buffered, encode: true);
    }

    private void Buffered(byte[] bytes, int offset, int count) {
        while (count > 0) {
            int take = Math.Min(count, _chunk.Length - _buffered);
            Buffer.BlockCopy(bytes, offset, _chunk, _buffered, take);
            _buffered += take;
            offset += take;
            count -= take;
            if (_buffered == _chunk.Length) WriteChunk();
        }
    }

    private void WriteChunk() {
        _encoder!.WriteChunk(_target, _chunk, _buffered, _token);
        _buffered = 0;
    }
}
