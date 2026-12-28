namespace OfficeIMO.Core.Internal.OpenXml;

internal sealed partial class OfficeXmlPullReader {
    // Large enough that few rows span two reads, small enough for the processor's cache.
    private const int RowWindowLength = 128 * 1024;

    private Stream? _rowSource;
    private byte[]? _rowBuffer;
    private int _filled;
    private int _rowsEnd;
    private int _retained = -1;

    /// <summary>
    /// Creates a reader over a worksheet that keeps only the rows being read in memory. The caller calls
    /// <see cref="NextRows"/> between the rows and disposes the reader's buffer with <see cref="ReleaseRows"/>.
    /// Everything before the first row and after the last one is held whole.
    /// </summary>
    /// <remarks>Markup in which a row ends elsewhere, such as a row inside a cell, fails as if the part were cut off.</remarks>
    internal static OfficeXmlPullReader OpenRows(Stream source, long length, OfficeXmlNamespaces.Table? namespaces = null) {
        byte[] buffer = System.Buffers.ArrayPool<byte>.Shared.Rent((int)Math.Max(4, Math.Min(length, RowWindowLength)));
        try {
            int filled = Fill(source, buffer, 0);
            if (filled >= 2 && !(buffer[0] == '<' && buffer[1] != 0 || buffer[0] == 0xEF)) {
                // UTF-16 and UTF-32 parts are transcoded whole; anything else that starts this way is unusual too.
                while (filled == buffer.Length) {
                    Grow(ref buffer, filled);
                    filled += Fill(source, buffer, filled);
                }
                return new OfficeXmlPullReader(buffer, filled, namespaces, processMarkupCompatibility: false) { _rowBuffer = buffer };
            }
            var reader = new OfficeXmlPullReader(buffer, CompleteCharacters(buffer, filled), namespaces, processMarkupCompatibility: false) {
                _rowSource = source, _rowBuffer = buffer, _filled = filled
            };
            try {
                reader.LoadRows();
            } finally {
                buffer = reader._rowBuffer!;
            }
            return reader;
        } catch {
            System.Buffers.ArrayPool<byte>.Shared.Return(buffer);
            throw;
        }
    }

    /// <summary>The end of the bytes in <see cref="Data"/>.</summary>
    internal int DataEnd => _end;

    /// <summary>
    /// Whether <see cref="NextRows"/> will replace the rows read so far, after which positions in <see cref="Data"/> are
    /// no longer valid. The reader must be inside <c>sheetData</c> and between two rows.
    /// </summary>
    internal bool NeedsRows {
        get {
            if (_rowSource == null || _pendingEnd) return false;
            // The start tags of the open elements stay in front of the rows.
            if (_retained < 0) _retained = _position;
            return _position >= _rowsEnd;
        }
    }

    /// <summary>Loads the next rows in place of those read so far.</summary>
    internal void NextRows() {
        int shift = _position - _retained;
        Buffer.BlockCopy(_data, _position, _data, _retained, _filled - _position);
        _position = _retained;
        _end -= shift;
        _filled -= shift;
        _markupStart = _markupEnd = _position;
        LoadRows();
    }

    internal void ReleaseRows() {
        byte[]? buffer = _rowBuffer;
        _rowBuffer = null;
        _rowSource = null;
        if (buffer != null) System.Buffers.ArrayPool<byte>.Shared.Return(buffer);
    }

    // Reads until the buffer holds the end of a row, or everything when no row follows or the rows end in it.
    private void LoadRows() {
        while (true) {
            var unread = new ReadOnlySpan<byte>(_data, _position, _end - _position);
            int last = unread.LastIndexOf("</row>"u8);
            if (last >= 0 && unread.IndexOf("</sheetData"u8) < 0) {
                _rowsEnd = _position + last + 6;
                return;
            }
            if (_filled == _data.Length) {
                Grow(ref _data, _filled);
                _rowBuffer = _data;
            }
            int read = Fill(_rowSource!, _data, _filled);
            _filled += read;
            int end = read == 0 ? _filled : CompleteCharacters(_data, _filled);
            if (!IsValidUtf8(_data, _end, end - _end)) throw Malformed("The part is not valid UTF-8.");
            _end = end;
            if (read == 0) {
                _rowSource = null;
                return;
            }
        }
    }

    private static int Fill(Stream source, byte[] buffer, int offset) {
        int start = offset;
        while (offset < buffer.Length) {
            int read = source.Read(buffer, offset, buffer.Length - offset);
            if (read <= 0) break;
            offset += read;
        }
        return offset - start;
    }

    private static void Grow(ref byte[] buffer, int used) {
        byte[] larger = System.Buffers.ArrayPool<byte>.Shared.Rent(checked(buffer.Length * 2));
        Buffer.BlockCopy(buffer, 0, larger, 0, used);
        byte[] smaller = buffer;
        buffer = larger;
        System.Buffers.ArrayPool<byte>.Shared.Return(smaller);
    }

    // The end of the last whole UTF-8 character.
    private static int CompleteCharacters(byte[] data, int end) {
        for (int back = 1; back <= 3 && back <= end; back++) {
            byte value = data[end - back];
            if ((value & 0xC0) == 0x80) continue;
            int length = value >= 0xF0 ? 4 : value >= 0xE0 ? 3 : value >= 0xC0 ? 2 : 1;
            return length > back ? end - back : end;
        }
        return end;
    }
}
