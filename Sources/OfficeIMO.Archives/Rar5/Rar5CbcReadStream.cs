using System.Security.Cryptography;

namespace OfficeIMO.Archives.Rar5;

/// <summary>Decrypts one aligned logical ciphertext stream without taking source ownership or reading past the requested blocks.</summary>
internal sealed class Rar5CbcReadStream : Stream {
    internal const int BlockSize = 16;
    private readonly Func<byte[], int, int, int> _readCiphertext;
    private readonly CancellationToken _token;
    private readonly ICryptoTransform _transform;
    private readonly byte[] _tail = new byte[BlockSize];
    private byte[] _cipher = new byte[BlockSize];
    private long _remaining;
    private int _tailStart = BlockSize;

    internal Rar5CbcReadStream(Stream source, long length, byte[] key, byte[] iv, CancellationToken token)
        : this(source.Read, length, key, iv, token) { }

    internal Rar5CbcReadStream(Func<byte[], int, int, int> readCiphertext, long length, byte[] key, byte[] iv, CancellationToken token) {
        if (length < 0 || length % BlockSize != 0)
            throw new ArchiveCorruptionException("The RAR5 ciphertext is not block-aligned.");
        _readCiphertext = readCiphertext;
        _remaining = length;
        _token = token;
        using var aes = Aes.Create();
        aes.Mode = CipherMode.CBC;
        aes.Padding = PaddingMode.None;
        _transform = aes.CreateDecryptor(key, iv);
    }

    internal static long AlignedLength(long size) {
        if (size > long.MaxValue - (BlockSize - 1))
            throw new ArchiveCorruptionException("The RAR5 ciphertext length exceeds the supported range.");
        return (size + BlockSize - 1) & ~(BlockSize - 1L);
    }

    internal int Read(byte[] buffer, int count) => Read(buffer, 0, count);

    public override int Read(byte[] buffer, int offset, int count) {
        _token.ThrowIfCancellationRequested();
        if (count == 0) return 0;
        if (_tailStart < BlockSize) return CopyTail(buffer, offset, count);
        if (_remaining == 0) return 0;

        int aligned = (int)Math.Min(Math.Min(count, 65536), _remaining) & ~(BlockSize - 1);
        if (aligned == 0) {
            DecryptBlock(_tail, 0, BlockSize);
            _tailStart = 0;
            return CopyTail(buffer, offset, count);
        }
        DecryptBlock(buffer, offset, aligned);
        return aligned;
    }

    private int CopyTail(byte[] buffer, int offset, int count) {
        int size = Math.Min(count, BlockSize - _tailStart);
        Buffer.BlockCopy(_tail, _tailStart, buffer, offset, size);
        _tailStart += size;
        return size;
    }

    private void DecryptBlock(byte[] buffer, int offset, int count) {
        if (_cipher.Length < count) _cipher = new byte[count];
        int filled = 0;
        while (filled < count) {
            _token.ThrowIfCancellationRequested();
            int read = _readCiphertext(_cipher, filled, count - filled);
            if (read == 0) throw new ArchiveCorruptionException("The RAR5 ciphertext is truncated.");
            filled += read;
        }
        if (_transform.TransformBlock(_cipher, 0, count, buffer, offset) != count)
            throw new ArchiveCorruptionException("The RAR5 encrypted block did not produce its full output.");
        _remaining -= count;
        _token.ThrowIfCancellationRequested();
    }

    protected override void Dispose(bool disposing) {
        if (disposing) {
            _transform.Dispose();
            Rar5EncryptionRecord.Clear(_tail);
        }
        base.Dispose(disposing);
    }

    public override bool CanRead => true;
    public override bool CanSeek => false;
    public override bool CanWrite => false;
    public override long Length => throw new NotSupportedException();
    public override long Position {
        get => throw new NotSupportedException();
        set => throw new NotSupportedException();
    }
    public override void Flush() => throw new NotSupportedException();
    public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
    public override void SetLength(long value) => throw new NotSupportedException();
    public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
}
