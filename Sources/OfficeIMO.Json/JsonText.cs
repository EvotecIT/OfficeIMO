#if NET
using System.Buffers;
#endif
using System.Globalization;
using System.Text;

namespace OfficeIMO.Json;

internal static class JsonText {
    /// <summary>Checks that each UTF-16 surrogate belongs to a complete pair.</summary>
    internal static bool IsWellFormedUtf16(string text) {
        for (int i = 0; i < text.Length; i++) {
            if (!char.IsSurrogate(text[i])) continue;
            if (i + 1 >= text.Length || !char.IsSurrogatePair(text[i], text[i + 1])) return false;
            i++;
        }
        return true;
    }
}

/// <summary>Collects compact JSON in a buffer, so its many short parts cost little. Each method returns whether the text is still within the limit.</summary>
internal sealed class JsonTextBuilder : IDisposable {
    private const int MaxCheckedAtOnce = 2048;
    private readonly int _limit;
    private int _count;
#if NET
    // Large buffers of its own would make every large text cost a full garbage collection.
    private char[] _buffer = ArrayPool<char>.Shared.Rent(256);

    private int Length => _count;

    public override string ToString() => new string(_buffer, 0, _count);

    public void Dispose() {
        ArrayPool<char>.Shared.Return(_buffer);
        _buffer = [];
        _count = 0;
    }

    private void MakeRoom(int length) {
        char[] larger = ArrayPool<char>.Shared.Rent((int)Math.Max(_count + (long)length, Math.Min(_buffer.Length * 2L, Array.MaxLength)));
        Array.Copy(_buffer, larger, _count);
        ArrayPool<char>.Shared.Return(_buffer);
        _buffer = larger;
    }
#else
    private const int MaxBuffer = 4096;
    private char[] _buffer = new char[64];
    // The text before the buffer, once there is too much for one buffer.
    private StringBuilder? _written;

    private int Length => _written is null ? _count : _written.Length + _count;

    public override string ToString() => _written is null ? new string(_buffer, 0, _count) : _written.Append(_buffer, 0, _count).ToString();

    public void Dispose() {
    }

    /// <summary>Grows a small buffer, or moves a full one to the text before it.</summary>
    private void MakeRoom(int length) {
        if (_buffer.Length < MaxBuffer) {
            Array.Resize(ref _buffer, Math.Min(MaxBuffer, Math.Max(_buffer.Length * 2, _count + length)));
            if (_buffer.Length - _count >= length) return;
        }
        (_written ??= new StringBuilder()).Append(_buffer, 0, _count);
        _count = 0;
    }
#endif

    public JsonTextBuilder(int limit) => _limit = limit;

    public bool Append(char c) {
        if (_count == _buffer.Length) MakeRoom(1);
        _buffer[_count++] = c;
        return Length <= _limit;
    }

    public bool Append(string value) => Append(value, 0, value.Length);

    /// <summary>Appends a part of a text, up to just past the limit.</summary>
    private bool Append(string value, int start, int length) {
        int room = _limit - Length;
        bool fits = length <= room;
        if (!fits) length = Math.Min(length, Math.Max(0, room) + 1);
        while (length > 0) {
            if (_buffer.Length - _count < length) MakeRoom(length);
            int part = Math.Min(length, _buffer.Length - _count);
            value.CopyTo(start, _buffer, _count, part);
            _count += part;
            start += part;
            length -= part;
        }
        return fits;
    }

    /// <summary>Appends a text as a JSON string.</summary>
    public bool AppendQuoted(string value) {
        if (value.Length <= MaxCheckedAtOnce) {
            // Checks and copies in one pass, which is all that most text needs.
            if (_buffer.Length - _count < value.Length + 2) MakeRoom(value.Length + 2);
            char[] buffer = _buffer;
            int end = _count;
            buffer[end++] = '"';
            foreach (char c in value) {
                if (c < ' ' || c == '"' || c == '\\') return AppendEscaped(value);
                buffer[end++] = c;
            }
            buffer[end++] = '"';
            _count = end;
            return Length <= _limit;
        }
        return AppendEscaped(value);
    }

    private bool AppendEscaped(string value) {
        Append('"');
        // A preview looks no further into a long text than it can show.
        int start = 0, end = Math.Min(value.Length, Math.Max(0, _limit - Length) + 1);
        for (int i = 0; i < end; i++) {
            char c = value[i];
            if (c >= ' ' && c != '"' && c != '\\') continue;
            if (!Append(value, start, i - start)) return false;
            start = i + 1;
            switch (c) {
                case '"': Append("\\\""); break;
                case '\\': Append("\\\\"); break;
                case '\n': Append("\\n"); break;
                case '\r': Append("\\r"); break;
                case '\t': Append("\\t"); break;
                case '\b': Append("\\b"); break;
                case '\f': Append("\\f"); break;
                default: Append("\\u" + ((int)c).ToString("x4", CultureInfo.InvariantCulture)); break;
            }
        }
        return Append(value, start, end - start) && end == value.Length && Append('"');
    }

    /// <summary>Appends <paramref name="digits"/> × 10^-<paramref name="scale"/> without an exponent. Numbers have up to 18 digits.</summary>
    public bool AppendNumber(long digits, int scale) {
        if (_buffer.Length - _count < 32) MakeRoom(32);
        if (digits < 0) {
            _buffer[_count++] = '-';
            digits = -digits;
        }
        int length = 1;
        for (long rest = digits; rest >= 10; rest /= 10) length++;
        // At least one digit before the point.
        length = Math.Max(length, scale + 1);
        int end = _count + length + (scale > 0 ? 1 : 0);
        _count = end;
        for (int i = 0; i < length; i++) {
            if (i == scale && scale > 0) _buffer[--end] = '.';
            _buffer[--end] = (char)('0' + digits % 10);
            digits /= 10;
        }
        return Length <= _limit;
    }
}
