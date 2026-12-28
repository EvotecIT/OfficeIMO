namespace OfficeIMO.Email.AddressBook;

internal sealed class OabSource {
    private readonly string? _filePath;
    private readonly Func<string, FileStream>? _open;
    private readonly Stream? _stream;
    private readonly long _restorePosition;

    private OabSource(string sourcePath, string sourceName, string filePath, long length, Func<string, FileStream>? open) {
        SourcePath = sourcePath;
        SourceName = sourceName;
        _filePath = filePath;
        _open = open;
        Length = length;
    }

    private OabSource(string sourceName, Stream stream, long baseOffset, long length) {
        SourcePath = sourceName;
        SourceName = sourceName;
        _stream = stream;
        BaseOffset = baseOffset;
        _restorePosition = baseOffset;
        Length = length;
    }

    internal string SourcePath { get; }
    internal string SourceName { get; }
    internal long BaseOffset { get; }
    internal long Length { get; }
    internal static OabSource FromFile(string path, Func<string, FileStream>? open = null) {
        string fullPath = Path.GetFullPath(path);
        var file = new FileInfo(fullPath);
        return new OabSource(fullPath, file.Name, fullPath, file.Length, open);
    }

    internal static OabSource FromStream(Stream stream, string sourceName) {
        ArgumentNullException.ThrowIfNull(stream);
        if (!stream.CanRead) throw new ArgumentException("OAB stream must be readable.", nameof(stream));
        if (!stream.CanSeek) throw new ArgumentException("OAB stream must be seekable for lazy record access.", nameof(stream));
        ArgumentNullException.ThrowIfNull(sourceName);
        long offset = stream.Position;
        return new OabSource(sourceName, stream, offset, checked(stream.Length - offset));
    }

    internal OabStreamLease OpenRead() {
        if (_filePath != null) {
            FileStream stream = _open?.Invoke(_filePath) ?? new FileStream(_filePath, FileMode.Open, FileAccess.Read,
                FileShare.ReadWrite | FileShare.Delete, 64 * 1024, FileOptions.SequentialScan);
            return new OabStreamLease(stream, ownsStream: true, restorePosition: null);
        }
        if (_stream == null) throw new ObjectDisposedException(nameof(OabSource));
        long current = _stream.Position;
        _stream.Position = BaseOffset;
        return new OabStreamLease(_stream, ownsStream: false, restorePosition: current);
    }

    internal string ComputeFingerprint(CancellationToken cancellationToken) {
        using OabStreamLease lease = OpenRead();
        Stream stream = lease.Stream;
        long position = stream.Position;
        try {
            stream.Position = BaseOffset;
            using var hash = System.Security.Cryptography.IncrementalHash.CreateHash(
                System.Security.Cryptography.HashAlgorithmName.SHA256);
            var buffer = new byte[64 * 1024];
            long remaining = Length;
            while (remaining > 0) {
                cancellationToken.ThrowIfCancellationRequested();
                int read = stream.Read(buffer, 0, (int)Math.Min(buffer.Length, remaining));
                if (read == 0) throw new EndOfStreamException("The OAB source changed while it was fingerprinted.");
                hash.AppendData(buffer, 0, read);
                remaining -= read;
            }
            return EmailHashing.ToHexLower(hash.GetHashAndReset());
        } finally {
            stream.Position = position;
        }
    }

    internal void RestoreCallerPosition() {
        if (_stream != null && _stream.CanSeek) _stream.Position = _restorePosition;
    }
}

internal sealed class OabStreamLease : IDisposable {
    private readonly bool _ownsStream;
    private readonly long? _restorePosition;
    private bool _disposed;

    internal OabStreamLease(Stream stream, bool ownsStream, long? restorePosition) {
        Stream = stream;
        _ownsStream = ownsStream;
        _restorePosition = restorePosition;
    }

    internal Stream Stream { get; }

    public void Dispose() {
        if (_disposed) return;
        _disposed = true;
        if (_ownsStream) {
            Stream.Dispose();
        } else if (_restorePosition.HasValue && Stream.CanSeek) {
            Stream.Position = _restorePosition.Value;
        }
    }
}
