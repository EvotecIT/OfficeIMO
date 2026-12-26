using OfficeIMO.Core.Internal;

namespace OfficeIMO.Email.Store;

/// <summary>
/// Walks the members of a TAR stream forward. Names are only labels here and never reach the file system. Damage throws
/// <see cref="InvalidDataException"/> and leaves the members already returned usable.
/// </summary>
internal sealed class ZimbraTarReader {
    private const int MaxExtensionBytes = 1024 * 1024;
    private const int MaxNameBytes = 32 * 1024;
    private readonly Stream _input;
    private readonly long _maximumBytes;
    private readonly int _maximumEntries;
    private readonly CancellationToken _cancellationToken;
    private readonly byte[] _block = new byte[OfficeTarFormat.Block];
    private readonly byte[] _buffer = new byte[64 * 1024];
    private long _bytesRead;
    private long _remaining;
    private int _padding;
    private int _entries;
    private string? _globalName;
    private string? _globalSize;
    private string? _globalTime;

    internal ZimbraTarReader(Stream input, long maximumBytes, int maximumEntries, CancellationToken cancellationToken) {
        _input = input;
        _maximumBytes = maximumBytes;
        _maximumEntries = maximumEntries;
        _cancellationToken = cancellationToken;
    }

    internal string Name { get; private set; } = string.Empty;
    internal long Size { get; private set; }
    internal long Seconds { get; private set; }
    internal int Mode { get; private set; }
    internal bool IsDirectory { get; private set; }
    internal bool IsFile { get; private set; }
    /// <summary>Whether the archive ended with its end marker, so nothing was cut off.</summary>
    internal bool IsComplete { get; private set; }

    internal bool Next() {
        string? longName = null, paxName = null, paxSize = null, paxTime = null;
        while (true) {
            _cancellationToken.ThrowIfCancellationRequested();
            SkipContent();
            int count = Fill(_block, _block.Length);
            if (count == 0) return false;
            if (count < _block.Length) throw new InvalidDataException("The archive ends inside a member header.");
            if (OfficeTarFormat.IsZeroBlock(_block)) {
                // Only a second zero block or the end of the file makes this the end marker; members could follow a stray one.
                Fill(_block, _block.Length);
                if (!OfficeTarFormat.IsZeroBlock(_block)) throw new InvalidDataException("An empty block stands between members.");
                IsComplete = true;
                // Reading to the end lets the decompressor check the stream's checksum.
                while (Read(_buffer, _buffer.Length) > 0) { }
                return false;
            }
            if (!OfficeTarFormat.HasValidChecksum(_block)) throw new InvalidDataException("A member header is damaged.");
            if (++_entries > _maximumEntries) {
                throw EmailStoreLimit.Exceeded(nameof(EmailStoreReaderOptions.MaxArchiveEntries), _entries, _maximumEntries);
            }
            char type = (char)_block[156];
            SetSize(OfficeTarFormat.ParseNumber(_block, 124, 12, "size"));
            switch (type) {
                case 'x':
                    ReadPax(ReadContent(MaxExtensionBytes), ref paxName, ref paxSize, ref paxTime);
                    continue;
                case 'L':
                    byte[] name = ReadContent(MaxNameBytes);
                    int length = Array.IndexOf(name, (byte)0);
                    longName = Encoding.UTF8.GetString(name, 0, length < 0 ? name.Length : length);
                    continue;
                case 'g':
                    // These apply to every later member that does not say otherwise.
                    ReadPax(ReadContent(MaxExtensionBytes), ref _globalName, ref _globalSize, ref _globalTime);
                    continue;
                case 'K':
                    continue;
            }
            // An empty pax value cancels a global one, which leaves the header field.
            paxTime ??= _globalTime;
            paxSize ??= _globalSize;
            paxName = string.IsNullOrEmpty(paxName) ? longName ?? (paxName == null ? _globalName : null) : paxName;
            Seconds = string.IsNullOrEmpty(paxTime)
                ? OfficeTarFormat.ParseNumber(_block, 136, 12, "time")
                : OfficeTarFormat.ParseTime(paxTime!)?.ToUnixTimeSeconds() ?? 0;
            Mode = (int)(OfficeTarFormat.ParseNumber(_block, 100, 8, "mode") & 0xFFF);
            if (!string.IsNullOrEmpty(paxSize)) SetSize(OfficeTarFormat.ParseDecimal(paxSize!, "size"));
            if (!string.IsNullOrEmpty(paxName)) Name = paxName!;
            else {
                OfficeTarFormat.ReadName(_block, out byte[] bytes, out int nameLength);
                Name = Encoding.UTF8.GetString(bytes, 0, nameLength);
            }
            bool regular = type is '0' or '\0' or '7';
            IsDirectory = type == '5' || regular && Name.EndsWith("/", StringComparison.Ordinal);
            IsFile = regular && !IsDirectory;
            // Links and devices carry no content whatever size their header declares.
            if (!regular && type is >= '1' and <= '6') SetSize(0);
            return true;
        }
    }

    /// <summary>Reads the current member into memory. The declared size is checked before anything is allocated.</summary>
    internal byte[] ReadContent(long maximum, string? limitName = null) {
        if (Size > maximum) {
            throw limitName == null
                ? new InvalidDataException("A member header extension is too large.")
                : EmailStoreLimit.Exceeded(limitName, Size, maximum);
        }
        using var content = new MemoryStream((int)Math.Min(Size, _buffer.Length));
        CopyContent(content);
        return content.ToArray();
    }

    internal void CopyContent(Stream destination) {
        while (_remaining > 0) {
            _cancellationToken.ThrowIfCancellationRequested();
            int count = Read(_buffer, (int)Math.Min(_buffer.Length, _remaining));
            if (count == 0) throw new InvalidDataException("The archive ends inside a member.");
            destination.Write(_buffer, 0, count);
            _remaining -= count;
        }
    }

    private void SetSize(long size) {
        if (size < 0) throw new InvalidDataException("A member declares a negative size.");
        Size = size;
        _remaining = size;
        _padding = OfficeTarFormat.Padding(size);
    }

    private void SkipContent() {
        CopyContent(Stream.Null);
        if (_padding > 0 && Fill(_block, _padding) < _padding) throw new InvalidDataException("The archive ends inside a member.");
        _padding = 0;
    }

    private static void ReadPax(byte[] data, ref string? name, ref string? size, ref string? time) {
        int offset = 0;
        while (OfficeTarFormat.NextPaxRecord(data, ref offset, out string key, out int start, out int count)) {
            string value = Encoding.UTF8.GetString(data, start, count);
            if (key == "path") {
                if (count > MaxNameBytes) throw new InvalidDataException("A member name is too long.");
                name = value;
            } else if (key == "size") size = value;
            else if (key == "mtime") time = value;
        }
    }

    private int Fill(byte[] buffer, int count) {
        int total = 0;
        while (total < count) {
            int read = Read(buffer, count - total, total);
            if (read == 0) break;
            total += read;
        }
        return total;
    }

    private int Read(byte[] buffer, int count, int offset = 0) {
        _cancellationToken.ThrowIfCancellationRequested();
        int read = _input.Read(buffer, offset, count);
        _bytesRead += read;
        if (_bytesRead > _maximumBytes) {
            throw EmailStoreLimit.Exceeded(nameof(EmailStoreReaderOptions.MaxArchiveDecodedBytes), _bytesRead, _maximumBytes);
        }
        return read;
    }
}
