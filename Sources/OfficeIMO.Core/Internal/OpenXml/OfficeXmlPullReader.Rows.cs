namespace OfficeIMO.Core.Internal.OpenXml;

internal sealed partial class OfficeXmlPullReader {
    // Large enough that few rows span two reads, small enough for the processor's cache.
    private const int RowWindowLength = 128 * 1024;
    // Holds the widest rows of ordinary sheets. A sheet with a longer row is held whole.
    private const int LongRowWindowLength = 1024 * 1024;

    private Stream? _rowSource;
    private byte[]? _rowBuffer;
    private int _filled;
    private long _unreadLength;
    private byte[]? _rowEnd;
    private byte[]? _rowsElementEnd;
    private int _rowsEnd;
    private int _retained = -1;

    /// <summary>
    /// Creates a reader over a worksheet that keeps only the rows being read in memory. The caller calls
    /// <see cref="NextRows"/> between the rows and disposes the reader's buffer with <see cref="ReleaseRows"/>.
    /// Everything before the first row and after the last one is held whole.
    /// </summary>
    /// <remarks>
    /// Rows are found by their end tag, with the prefix of the <c>sheetData</c> element. A part without such rows is held
    /// whole, and so is everything from the first comment or CDATA section on, as either may contain the text of an end tag.
    /// </remarks>
    internal static OfficeXmlPullReader OpenRows(Stream source, long length, OfficeXmlNamespaces.Table? namespaces = null) {
        byte[] buffer = System.Buffers.ArrayPool<byte>.Shared.Rent((int)Math.Max(4, Math.Min(length, RowWindowLength)));
        try {
            int filled = Fill(source, buffer, 0);
            // UTF-16 and UTF-32 parts are transcoded whole; anything else that starts this way is unusual too.
            bool utf8 = filled >= 2 && (buffer[0] == '<' && buffer[1] != 0 || buffer[0] == 0xEF);
            if (!utf8) filled = FillRest(source, ref buffer, filled, length - filled);
            var reader = new OfficeXmlPullReader(buffer, utf8 ? CompleteCharacters(buffer, filled) : filled, namespaces, processMarkupCompatibility: false) {
                _rowBuffer = buffer
            };
            if (!utf8) return reader;
            reader._rowSource = source;
            reader._filled = filled;
            reader._unreadLength = length - filled;
            try {
                reader.FindRowTags();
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

    // Takes the end tags from the start tag of sheetData, when it is in the buffer.
    private void FindRowTags() {
        var part = new ReadOnlySpan<byte>(_data, 0, _end);
        for (int start = 0; ;) {
            int found = part.Slice(start).IndexOf("sheetData"u8);
            if (found < 0) return;
            int name = start + found, tag = part.Slice(0, name).LastIndexOf((byte)'<');
            start = name + 9;
            if (tag < 0 || start >= part.Length || part[start] is not ((byte)'>' or (byte)' ' or (byte)'\t' or (byte)'\r' or (byte)'\n')) continue;
            ReadOnlySpan<byte> prefix = part.Slice(tag + 1, name - tag - 1);
            if (prefix.Length != 0 && prefix.IndexOf((byte)':') != prefix.Length - 1) continue;
            _rowEnd = [(byte)'<', (byte)'/', .. prefix, .. "row>"u8];
            _rowsElementEnd = [(byte)'<', (byte)'/', .. prefix, .. "sheetData"u8];
            return;
        }
    }

    // Reads until the buffer holds the end of a row, or everything when no row follows or the rows end in it.
    private void LoadRows() {
        while (_rowEnd != null) {
            var unread = new ReadOnlySpan<byte>(_data, _position, _end - _position);
            if (unread.IndexOf(_rowsElementEnd) >= 0 || unread.IndexOf("<!"u8) >= 0) break;
            int last = unread.LastIndexOf(_rowEnd);
            if (last >= 0) {
                _rowsEnd = _position + last + _rowEnd.Length;
                return;
            }
            if (_filled == _data.Length) {
                if (_data.Length >= LongRowWindowLength || _unreadLength <= LongRowWindowLength) break;
                _rowBuffer = Resize(_data, _filled, LongRowWindowLength);
                _data = _rowBuffer;
            }
            int read = Fill(_rowSource!, _data, _filled);
            if (read == 0) break;
            _unreadLength -= read;
            Accept(_filled + read, whole: false);
        }
        LoadRest();
    }

    private void LoadRest() {
        int filled = FillRest(_rowSource!, ref _rowBuffer!, _filled, _unreadLength);
        _data = _rowBuffer!;
        Accept(filled, whole: true);
        _rowSource = null;
    }

    private void Accept(int filled, bool whole) {
        _filled = filled;
        int end = whole ? filled : CompleteCharacters(_data, filled);
        if (!IsValidUtf8(_data, _end, end - _end)) throw Malformed("The part is not valid UTF-8.");
        _end = end;
    }

    // Reads what is left into one buffer of the length the part declares, and the source to its end.
    private static int FillRest(Stream source, ref byte[] buffer, int filled, long left) {
        if (left > int.MaxValue - 64 - filled) throw Malformed("The part is too long.");
        int length = filled + (int)Math.Max(0, left);
        if (length > buffer.Length) buffer = Resize(buffer, filled, length);
        while (filled < length) {
            int read = source.Read(buffer, filled, length - filled);
            if (read <= 0) throw Malformed("The part ends before its declared length.");
            filled += read;
        }
        if (source.ReadByte() >= 0) throw Malformed("The part is longer than declared.");
        return filled;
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

    private static byte[] Resize(byte[] buffer, int used, int length) {
        byte[] larger = System.Buffers.ArrayPool<byte>.Shared.Rent(length);
        Buffer.BlockCopy(buffer, 0, larger, 0, used);
        System.Buffers.ArrayPool<byte>.Shared.Return(buffer);
        return larger;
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
