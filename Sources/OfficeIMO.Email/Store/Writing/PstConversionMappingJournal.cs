using OfficeIMO.Core.Internal;

namespace OfficeIMO.Email.Store;

/// <summary>Sequential, delete-on-close source-to-destination verification mappings.</summary>
internal sealed class PstConversionMappingJournal : IDisposable {
    private const int MaximumStringBytes = 16 * 1024 * 1024;
    private const int FingerprintBytes = 32;
    private readonly string _path;
    private readonly FileStream _stream;
    private readonly BinaryWriter _writer;
    private readonly bool _includeSourceFingerprint;
    private bool _deleteOnDispose;
    private bool _reading;
    private bool _disposed;

    internal PstConversionMappingJournal(string destinationPath, bool includeSourceFingerprint = false) {
        _includeSourceFingerprint = includeSourceFingerprint;
        _path = OfficeFileCommit.CreateTemporaryPath(destinationPath);
        _stream = new FileStream(_path, FileMode.CreateNew, FileAccess.ReadWrite, FileShare.Read,
            64 * 1024, FileOptions.SequentialScan | FileOptions.DeleteOnClose);
        _writer = new BinaryWriter(_stream, Encoding.UTF8, leaveOpen: true);
        _deleteOnDispose = true;
    }

    internal PstConversionMappingJournal(string path, bool resume, long committedLength,
        int committedCount) {
        _path = System.IO.Path.GetFullPath(path);
        string? directory = System.IO.Path.GetDirectoryName(_path);
        if (!string.IsNullOrEmpty(directory)) Directory.CreateDirectory(directory);
        _stream = new FileStream(_path, resume ? FileMode.Open : FileMode.CreateNew,
            FileAccess.ReadWrite, FileShare.Read, 64 * 1024, FileOptions.SequentialScan);
        if (committedLength < 0 || committedLength > _stream.Length) {
            throw new InvalidDataException("The conversion mapping checkpoint length is invalid.");
        }
        if (resume) _stream.SetLength(committedLength);
        _stream.Position = committedLength;
        _writer = new BinaryWriter(_stream, Encoding.UTF8, leaveOpen: true);
        _deleteOnDispose = false;
        Count = committedCount;
    }

    internal int Count { get; private set; }

    internal long Length => _stream.Length;

    internal string Path => _path;

    internal long FlushDurable() {
        _writer.Flush();
        _stream.Flush(flushToDisk: true);
        return _stream.Length;
    }

    internal void DeleteOnDispose() => _deleteOnDispose = true;

    internal void Add(int ordinal, EmailStoreItemReference source, string destinationFolderId,
        string destinationItemId, byte[]? sourceFingerprint = null) {
        if (_reading) throw new InvalidOperationException("The conversion mapping journal is already being read.");
        if (_includeSourceFingerprint ? sourceFingerprint?.Length != FingerprintBytes : sourceFingerprint != null) {
            throw new InvalidOperationException("The source fingerprint does not match the journal format.");
        }
        _writer.Write(ordinal);
        byte flags = 0;
        if (source.IsAssociated) flags |= 1;
        if (source.IsOrphaned) flags |= 2;
        _writer.Write(flags);
        _writer.Write(source.Id.Value);
        _writer.Write(source.FolderId.Value);
        _writer.Write(destinationFolderId);
        _writer.Write(destinationItemId);
        if (sourceFingerprint != null) _writer.Write(sourceFingerprint);
        Count = checked(Count + 1);
    }

    internal IEnumerable<PstConversionItemMap> ReadAll() {
        if (_reading) throw new InvalidOperationException("The conversion mapping journal can be enumerated once.");
        _reading = true;
        _writer.Flush();
        _stream.Flush(flushToDisk: false);
        _stream.Position = 0;
        using (var reader = new BinaryReader(_stream, Encoding.UTF8, leaveOpen: true)) {
            for (int index = 0; index < Count; index++) {
                int ordinal = reader.ReadInt32();
                byte flags = reader.ReadByte();
                string sourceId = ReadBoundedString(reader);
                string sourceFolderId = ReadBoundedString(reader);
                string destinationFolderId = ReadBoundedString(reader);
                string destinationItemId = ReadBoundedString(reader);
                byte[]? sourceFingerprint = _includeSourceFingerprint ? reader.ReadBytes(FingerprintBytes) : null;
                if (sourceFingerprint != null && sourceFingerprint.Length != FingerprintBytes)
                    throw new InvalidDataException("A conversion mapping fingerprint is truncated.");
                var source = new EmailStoreItemReference(sourceId, sourceFolderId,
                    (flags & 1) != 0, (flags & 2) != 0);
                yield return new PstConversionItemMap(ordinal, source,
                    destinationFolderId, destinationItemId, sourceFingerprint);
            }
            if (_stream.Position != _stream.Length) {
                throw new InvalidDataException("The conversion mapping journal has trailing data.");
            }
        }
    }

    private static string ReadBoundedString(BinaryReader reader) {
        long start = reader.BaseStream.Position;
        string value = reader.ReadString();
        if (reader.BaseStream.Position - start > MaximumStringBytes) {
            throw new InvalidDataException("A conversion mapping identifier exceeds the configured journal bound.");
        }
        return value;
    }

    public void Dispose() {
        if (_disposed) return;
        _disposed = true;
        _writer.Dispose();
        _stream.Dispose();
        if (!_deleteOnDispose) return;
        try { if (File.Exists(_path)) File.Delete(_path); }
        catch (IOException) { }
        catch (UnauthorizedAccessException) { }
    }
}

internal sealed class PstConversionItemMap {
    internal PstConversionItemMap(int ordinal, EmailStoreItemReference source,
        string destinationFolderId, string destinationItemId, byte[]? sourceFingerprint) {
        Ordinal = ordinal;
        Source = source;
        DestinationFolderId = destinationFolderId;
        DestinationItemId = destinationItemId;
        SourceFingerprint = sourceFingerprint;
    }
    internal int Ordinal { get; }
    internal EmailStoreItemReference Source { get; }
    internal string DestinationFolderId { get; }
    internal string DestinationItemId { get; }
    internal byte[]? SourceFingerprint { get; }
}
