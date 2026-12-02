using System.Security.Cryptography;

namespace OfficeIMO.Archives.SevenZip;

/// <summary>Forward-only view of the declared unpadded bytes of one validated ciphertext extent.</summary>
internal sealed class SevenZipAesReadStream : Stream {
    private const int BufferSize = 64 * 1024;
    private readonly Stream _ciphertext;
    private readonly Aes _aes;
    private readonly ICryptoTransform _decryptor;
    private readonly CancellationToken _token;
    private readonly byte[] _input;
    private readonly byte[] _plaintext;
    private int _next;
    private int _available;
    private long _position;

    internal SevenZipAesReadStream(Stream ciphertext, long length, byte[] key, byte[] iv, CancellationToken token) {
        _ciphertext = ciphertext;
        _token = token;
        Length = length;
        int capacity = (int)Math.Min(BufferSize, ciphertext.Length);
        _input = new byte[capacity];
        _plaintext = new byte[capacity];
        _aes = Aes.Create();
        try {
            _aes.Mode = CipherMode.CBC;
            _aes.Padding = PaddingMode.None;
            _decryptor = _aes.CreateDecryptor(key, iv);
        } catch { _aes.Dispose(); throw; }
    }

    public override bool CanRead => true;
    public override bool CanSeek => false;
    public override bool CanWrite => false;
    public override long Length { get; }
    public override long Position { get => _position; set => throw new NotSupportedException(); }

    public override int Read(byte[] buffer, int offset, int count) {
        ArgumentNullException.ThrowIfNull(buffer);
        if (offset < 0 || count < 0 || offset > buffer.Length - count)
            throw new ArgumentOutOfRangeException(nameof(offset));
        if (count == 0 || !Refill()) return 0;
        int take = Math.Min(count, _available - _next);
        Buffer.BlockCopy(_plaintext, _next, buffer, offset, take);
        _next += take;
        _position += take;
        return take;
    }

    public override int ReadByte() {
        if (!Refill()) return -1;
        _position++;
        return _plaintext[_next++];
    }

    private bool Refill() {
        if (_position == Length) return false;
        if (_next < _available) return true;
        _token.ThrowIfCancellationRequested();
        int count = (int)Math.Min(_input.Length, _ciphertext.Length - _ciphertext.Position);
        if (count == 0) throw SevenZipInput.Invalid("The 7z AES ciphertext ends before its declared length.");
        SevenZipInput.Fill(_ciphertext, _input, 0, count, _token);
        int decoded = _decryptor.TransformBlock(_input, 0, count, _plaintext, 0);
        if (decoded != count) throw SevenZipInput.Invalid("The 7z AES decoder returned an inconsistent block length.");
        _next = 0;
        _available = (int)Math.Min(decoded, Length - _position);
        return _available > 0;
    }

    protected override void Dispose(bool disposing) {
        if (disposing) {
            Array.Clear(_plaintext, 0, _plaintext.Length);
            _decryptor.Dispose();
            _aes.Dispose();
            _ciphertext.Dispose();
        }
        base.Dispose(disposing);
    }

    public override void Flush() => throw new NotSupportedException();
    public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
    public override void SetLength(long value) => throw new NotSupportedException();
    public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
}
