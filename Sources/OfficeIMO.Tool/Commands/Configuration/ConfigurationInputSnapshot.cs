using OfficeIMO.Core.Internal;

namespace OfficeIMO.Tool.Commands.Configuration;

/// <summary>Keeps the exact input bytes for a configuration edit that may replace its source file.</summary>
internal sealed class ConfigurationInputSnapshot {
    private readonly string _path;
    private readonly byte[] _bytes;

    private ConfigurationInputSnapshot(string path, byte[] bytes) {
        _path = path;
        _bytes = bytes;
    }

    internal static async Task<ConfigurationInputSnapshot> CaptureAsync(string path, long maxBytes, CancellationToken cancellationToken) {
        string fullPath = Path.GetFullPath(path);
        await using FileStream source = File.OpenRead(fullPath);
        long length = source.Length;
        if (length > maxBytes) throw new OfficeLimitExceededException("tool", "MaxInputBytes", maxBytes, message: "The configuration exceeds its input size limit.");
        var bytes = new byte[checked((int)length)];
        await source.ReadExactlyAsync(bytes, cancellationToken).ConfigureAwait(false);
        if (source.ReadByte() >= 0) throw new IOException("The configuration changed while it was being read.");
        return new ConfigurationInputSnapshot(fullPath, bytes);
    }

    internal Stream OpenRead() => new MemoryStream(_bytes, writable: false);

    /// <summary>Atomically replaces the config if its content still matches the input used for the edit.</summary>
    internal Task SaveAsync(Func<Stream, CancellationToken, Task> writer, CancellationToken cancellationToken) =>
        OfficeFileCommit.WriteIfUnchangedAsync(_path, writer, Matches, cancellationToken);

    private bool Matches(string path) {
        try {
            using FileStream current = File.OpenRead(path);
            if (current.Length != _bytes.Length) return false;

            Span<byte> block = stackalloc byte[8192];
            int offset = 0;
            while (offset < _bytes.Length) {
                int read = Math.Min(block.Length, _bytes.Length - offset);
                Span<byte> chunk = block.Slice(0, read);
                current.ReadExactly(chunk);
                if (!chunk.SequenceEqual(_bytes.AsSpan(offset, read))) return false;
                offset += read;
            }
            return current.ReadByte() < 0;
        } catch (FileNotFoundException) {
            return false;
        } catch (DirectoryNotFoundException) {
            return false;
        } catch (EndOfStreamException) {
            return false;
        }
    }
}
