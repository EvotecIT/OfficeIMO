using System.Security.Cryptography;

namespace OfficeIMO.Excel;

/// <summary>A forward-only encrypted view that leaves the underlying scratch handle open for replay.</summary>
internal sealed class ExcelSpoolCipherStream : Stream {
    private readonly FileStream _file;
    private readonly ExcelSpoolCounterMode _counterMode;
    private readonly byte[]? _ciphertext;

    internal ExcelSpoolCipherStream(FileStream file, Aes cipher, bool reading) {
        _file = file;
        _ciphertext = reading ? null : new byte[ExcelSpoolCounterMode.BatchSize];
        _counterMode = new ExcelSpoolCounterMode(cipher);
    }

    internal bool WriteFailed { get; private set; }
    public override bool CanRead => _ciphertext == null;
    public override bool CanWrite => _ciphertext != null && !WriteFailed;
    public override bool CanSeek => false;
    public override long Length => throw new NotSupportedException();
    public override long Position {
        get => throw new NotSupportedException();
        set => throw new NotSupportedException();
    }

    public override void Write(byte[] buffer, int offset, int count) => WriteCiphertext(buffer.AsSpan(offset, count));

    private void WriteCiphertext(ReadOnlySpan<byte> plaintext) {
        if (!CanWrite) throw new NotSupportedException();
        try {
            while (!plaintext.IsEmpty) {
                int count = Math.Min(plaintext.Length, _ciphertext!.Length);
                _counterMode.Transform(plaintext.Slice(0, count), _ciphertext.AsSpan(0, count));
                _file.Write(_ciphertext, 0, count);
                plaintext = plaintext.Slice(count);
            }
        } catch {
            WriteFailed = true;
            throw;
        }
    }

    public override int Read(byte[] buffer, int offset, int count) => Decrypt(buffer.AsSpan(offset, count), _file.Read(buffer, offset, count));

    public override async Task<int> ReadAsync(byte[] buffer, int offset, int count, CancellationToken cancellationToken) {
        int read = await _file.ReadAsync(buffer, offset, count, cancellationToken).ConfigureAwait(false);
        return Decrypt(buffer.AsSpan(offset, count), read);
    }

#if NET8_0_OR_GREATER
    public override void Write(ReadOnlySpan<byte> buffer) => WriteCiphertext(buffer);

    public override int Read(Span<byte> buffer) => Decrypt(buffer, _file.Read(buffer));

    public override async ValueTask<int> ReadAsync(Memory<byte> buffer, CancellationToken cancellationToken = default) {
        int read = await _file.ReadAsync(buffer, cancellationToken).ConfigureAwait(false);
        return Decrypt(buffer.Span, read);
    }
#endif

    private int Decrypt(Span<byte> buffer, int count) {
        Span<byte> data = buffer.Slice(0, count);
        _counterMode.Transform(data, data);
        return count;
    }

    public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
    public override void SetLength(long value) => throw new NotSupportedException();
    public override void Flush() {
        try { _file.Flush(); }
        catch { WriteFailed = true; throw; }
    }

    protected override void Dispose(bool disposing) {
        if (disposing) _counterMode.Dispose();
        base.Dispose(disposing);
    }
}
