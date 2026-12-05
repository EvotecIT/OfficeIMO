using OfficeIMO.Core.Internal;

namespace OfficeIMO.Archives;

/// <summary>Size-first writing and publication for uncompressed archive members.</summary>
internal static class StoredArchiveWriter {
    internal static void Create(Stream destination, Action<Stream> write, CancellationToken token) {
        ArgumentNullException.ThrowIfNull(destination);
        if (!destination.CanWrite) throw new ArgumentException("A writable destination stream is required.", nameof(destination));
        token.ThrowIfCancellationRequested();
        using var staged = new ArchiveSpillStream();
        write(staged);
        token.ThrowIfCancellationRequested();
        staged.CopyTo(destination, CancellationToken.None);
    }

    internal static void Create(string destinationPath, Action<Stream> write, CancellationToken token) {
        ArgumentException.ThrowIfNullOrWhiteSpace(destinationPath);
        OfficeFileCommit.Write(Path.GetFullPath(destinationPath), write, token, OfficeFileCommit.ConflictPolicy.FailIfExists);
    }

    internal static void WritePayload(Stream destination, ArchiveWriteEntry entry, long maximum, bool checksum, byte[] buffer,
        Action<long, uint> writeHeader, CancellationToken token) {
        using Stream content = entry.OpenContent();
        if (!content.CanRead) throw new ArgumentException("An archive member requires a readable source stream: " + entry.Path);
        long expected = content.CanSeek ? content.Length - content.Position : -1;
        if (content.CanSeek && (expected < 0 || expected > maximum)) throw InvalidSize(entry);

        if (!checksum && content.CanSeek) {
            writeHeader(expected, 0);
            CopyExact(content, destination, expected, buffer, token);
            if (content.ReadByte() != -1) throw new IOException("The archive member grew during the write: " + entry.Path);
            return;
        }

        using var staged = new ArchiveSpillStream();
        long length = 0;
        uint sum = 0;
        while (true) {
            token.ThrowIfCancellationRequested();
            long remaining = maximum - length;
            int count = content.Read(buffer, 0, remaining >= buffer.Length ? buffer.Length : (int)remaining + 1);
            if (count == 0) break;
            if (count > remaining) throw InvalidSize(entry);
            if (checksum) for (int index = 0; index < count; index++) sum = unchecked(sum + buffer[index]);
            staged.Write(buffer, 0, count);
            length += count;
        }
        if (expected >= 0 && length != expected) throw new IOException("The archive member changed length during the write: " + entry.Path);
        token.ThrowIfCancellationRequested();
        writeHeader(length, sum);
        staged.Position = 0;
        CopyExact(staged, destination, length, buffer, token);
    }

    private static ArchiveCorruptionException InvalidSize(ArchiveWriteEntry entry) =>
        new("The archive member does not fit its format's size field: " + entry.Path);

    private static void CopyExact(Stream source, Stream destination, long length, byte[] buffer, CancellationToken token) {
        while (length > 0) {
            token.ThrowIfCancellationRequested();
            int read = source.Read(buffer, 0, (int)Math.Min(buffer.Length, length));
            if (read <= 0) throw new IOException("The archive member ended before its declared length.");
            destination.Write(buffer, 0, read);
            length -= read;
        }
        token.ThrowIfCancellationRequested();
    }
}
