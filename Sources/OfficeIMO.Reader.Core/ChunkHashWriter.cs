using System.Buffers;
using System.Security.Cryptography;
using System.Text;

namespace OfficeIMO.Reader;

/// <summary>
/// Streams chunk hash input as UTF-8 into SHA-256, or only counts its UTF-16 length, so the input is never built as one
/// string. The bytes hashed are the same as encoding the concatenated input with <see cref="Encoding.UTF8"/>.
/// </summary>
internal sealed class ChunkHashWriter : IDisposable {
    private const int CharBufferSize = 2048;
    private readonly IncrementalHash? _hash;
    private readonly Encoder? _encoder;
    private char[]? _chars;
    private byte[]? _bytes;
    private int _pending;

    private ChunkHashWriter(bool hash) {
        if (!hash) return;
        _hash = IncrementalHash.CreateHash(HashAlgorithmName.SHA256);
        _encoder = Encoding.UTF8.GetEncoder();
        _chars = ArrayPool<char>.Shared.Rent(CharBufferSize);
        _bytes = ArrayPool<byte>.Shared.Rent(Encoding.UTF8.GetMaxByteCount(CharBufferSize));
    }

    /// <summary>UTF-16 code units written so far.</summary>
    internal long Length { get; private set; }

    internal static ChunkHashWriter ForHash() => new(hash: true);

    internal static ChunkHashWriter ForLength() => new(hash: false);

    internal void Append(char value) {
        Length++;
        if (_chars is null) return;
        if (_pending == _chars.Length) Flush(final: false);
        _chars[_pending++] = value;
    }

    internal void Append(string value) {
        Length += value.Length;
        if (_chars is null) return;
        int offset = 0;
        while (offset < value.Length) {
            if (_pending == _chars.Length) Flush(final: false);
            int count = Math.Min(value.Length - offset, _chars.Length - _pending);
            value.CopyTo(offset, _chars, _pending, count);
            _pending += count;
            offset += count;
        }
    }

    /// <summary>Writes a value as its length, a colon and the value.</summary>
    internal void AppendFramed(string value) {
        AppendNumber(value.Length);
        Append(':');
        Append(value);
    }

    /// <summary>Writes the invariant decimal digits of a number, as <c>ToString(CultureInfo.InvariantCulture)</c> does.</summary>
    internal void AppendNumber(long value) {
        ulong magnitude;
        if (value < 0) {
            Append('-');
            magnitude = (ulong)(-(value + 1)) + 1;
        } else {
            magnitude = (ulong)value;
        }

        Span<char> digits = stackalloc char[20];
        int position = digits.Length;
        do {
            digits[--position] = (char)('0' + (int)(magnitude % 10));
            magnitude /= 10;
        } while (magnitude != 0);
        for (int index = position; index < digits.Length; index++) Append(digits[index]);
    }

    /// <summary>The number of characters <see cref="AppendNumber"/> writes for a value.</summary>
    internal static int CountDigits(long value) {
        int count = value < 0 ? 2 : 1;
        ulong magnitude = value < 0 ? (ulong)(-(value + 1)) + 1 : (ulong)value;
        while (magnitude >= 10) {
            magnitude /= 10;
            count++;
        }
        return count;
    }

    /// <summary>Completes the hash and returns it as lowercase hexadecimal.</summary>
    internal string FinishHex() {
        if (_hash is null) throw new InvalidOperationException("A length-only writer has no hash.");
        Flush(final: true);
        byte[] hash = _hash.GetHashAndReset();
        var result = new StringBuilder(hash.Length * 2);
        const string hex = "0123456789abcdef";
        foreach (byte value in hash) result.Append(hex[value >> 4]).Append(hex[value & 0xF]);
        return result.ToString();
    }

    private void Flush(bool final) {
        int written = _encoder!.GetBytes(_chars!, 0, _pending, _bytes!, 0, final);
        if (written > 0) _hash!.AppendData(_bytes!, 0, written);
        _pending = 0;
    }

    public void Dispose() {
        _hash?.Dispose();
        if (_chars is not null) ArrayPool<char>.Shared.Return(_chars);
        if (_bytes is not null) ArrayPool<byte>.Shared.Return(_bytes);
        _chars = null;
        _bytes = null;
    }
}
