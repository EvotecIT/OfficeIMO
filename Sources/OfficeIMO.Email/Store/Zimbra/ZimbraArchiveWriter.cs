using System.IO.Compression;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Email.Store;

/// <summary>
/// Writes the archive form that Zimbra imports without item descriptions: directories are folders, and the member's time and
/// owner write permission carry the item date and the read state.
/// </summary>
internal sealed class ZimbraArchiveWriter : IDisposable {
    private const int ReadMode = 0x1a4;      // rw-r--r--
    private const int UnreadMode = 0x124;    // r--r--r--
    private const int DirectoryMode = 0x1ed; // rwxr-xr-x
    private readonly GZipStream _output;
    private readonly byte[] _block = new byte[OfficeTarFormat.Block];
    private readonly byte[] _buffer = new byte[64 * 1024];
    private long _written;

    internal ZimbraArchiveWriter(Stream output) => _output = new GZipStream(output, CompressionLevel.Optimal, leaveOpen: true);

    internal void WriteDirectory(string path) =>
        // Zimbra's own reader expects GNU long names and does not document support for pax headers.
        _written += OfficeTarFormat.WriteGnuHeader(_output, _block, path + "/", '5', 0, 0, DirectoryMode);

    internal void WriteItem(string path, Stream content, DateTimeOffset? date, bool isRead, CancellationToken cancellationToken) {
        long length = content.Length;
        long seconds = Math.Max(0, date?.ToUnixTimeSeconds() ?? 0);
        _written += OfficeTarFormat.WriteGnuHeader(_output, _block, path, '0', length, seconds, isRead ? ReadMode : UnreadMode);
        content.Position = 0;
        for (long remaining = length; remaining > 0;) {
            cancellationToken.ThrowIfCancellationRequested();
            int count = content.Read(_buffer, 0, (int)Math.Min(_buffer.Length, remaining));
            if (count == 0) throw new EndOfStreamException("An item ended before its declared length.");
            _output.Write(_buffer, 0, count);
            remaining -= count;
        }
        WriteZeros(OfficeTarFormat.Padding(length));
        _written += length;
    }

    internal void Complete() {
        WriteZeros(2 * OfficeTarFormat.Block);
        WriteZeros((int)((OfficeTarFormat.Record - _written % OfficeTarFormat.Record) % OfficeTarFormat.Record));
    }

    public void Dispose() => _output.Dispose();

    private void WriteZeros(int count) {
        _written += count;
        Array.Clear(_block, 0, _block.Length);
        for (; count > 0; count -= _block.Length) _output.Write(_block, 0, Math.Min(count, _block.Length));
    }
}
