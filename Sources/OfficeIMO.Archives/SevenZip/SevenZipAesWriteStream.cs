using System.Security.Cryptography;

namespace OfficeIMO.Archives.SevenZip;

/// <summary>Encrypts one 7z packed stream with AES-256-CBC. <see cref="Finish"/> zero-fills the final block, so the
/// ciphertext is the logical length rounded up to 16 bytes. The destination stays open.</summary>
internal sealed class SevenZipAesWriteStream : Stream {
    private const int BufferSize = 64 * 1024;
    private readonly Stream _destination;
    private readonly Aes _aes;
    private readonly ICryptoTransform _encryptor;
    private readonly byte[] _plain = new byte[BufferSize];
    private readonly byte[] _cipher = new byte[BufferSize];
    private int _buffered;
    private bool _finished;

    internal SevenZipAesWriteStream(Stream destination, byte[] key, byte[] iv) {
        _destination = destination;
        Properties = SevenZipAes.WriterProperties(iv);
        _aes = Aes.Create();
        try {
            _aes.Mode = CipherMode.CBC;
            _aes.Padding = PaddingMode.None;
            _encryptor = _aes.CreateEncryptor(key, iv);
        } catch { _aes.Dispose(); throw; }
    }

    /// <summary>The coder properties naming this stream's IV.</summary>
    internal byte[] Properties { get; }

    /// <summary>The unpadded bytes written, which the AES coder declares as its output size.</summary>
    internal long LogicalLength { get; private set; }

    public override bool CanRead => false;
    public override bool CanSeek => false;
    public override bool CanWrite => !_finished;
    public override long Length => throw new NotSupportedException();
    public override long Position { get => LogicalLength; set => throw new NotSupportedException(); }

    public override void Write(byte[] buffer, int offset, int count) {
        ArgumentNullException.ThrowIfNull(buffer);
        if (_finished) throw new InvalidOperationException("The encrypted 7z stream is complete.");
        while (count > 0) {
            int chunk = Math.Min(count, _plain.Length - _buffered);
            Buffer.BlockCopy(buffer, offset, _plain, _buffered, chunk);
            _buffered += chunk;
            offset += chunk;
            count -= chunk;
            LogicalLength += chunk;
            if (_buffered == _plain.Length) Encrypt(_buffered);
        }
    }

    /// <summary>Writes the buffered bytes and the zero-filled tail of the last block.</summary>
    internal void Finish() {
        if (_finished) return;
        _finished = true;
        int padded = (_buffered + SevenZipAes.BlockSize - 1) / SevenZipAes.BlockSize * SevenZipAes.BlockSize;
        Array.Clear(_plain, _buffered, padded - _buffered);
        Encrypt(padded);
    }

    private void Encrypt(int count) {
        int blocks = count - count % SevenZipAes.BlockSize;
        if (blocks != 0) {
            _encryptor.TransformBlock(_plain, 0, blocks, _cipher, 0);
            _destination.Write(_cipher, 0, blocks);
        }
        Buffer.BlockCopy(_plain, blocks, _plain, 0, count - blocks);
        _buffered = count - blocks;
    }

    public override void Flush() { }
    public override int Read(byte[] buffer, int offset, int count) => throw new NotSupportedException();
    public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
    public override void SetLength(long value) => throw new NotSupportedException();

    protected override void Dispose(bool disposing) {
        if (disposing) {
            _encryptor.Dispose();
            _aes.Dispose();
            Array.Clear(_plain, 0, _plain.Length);
        }
        base.Dispose(disposing);
    }
}

/// <summary>The writer's derived AES key and IV source. One key serves every folder and the header of one archive;
/// each stream starts a fresh CBC chain from its own IV.</summary>
internal sealed class SevenZipAesWriterKey : IDisposable {
    private readonly byte[] _key;
    private readonly Action<byte[]>? _ivSource;
    private RandomNumberGenerator? _random;

    internal SevenZipAesWriterKey(string password, Action<byte[]>? ivSource, CancellationToken token) {
        _key = SevenZipAes.DeriveWriterKey(password, token);
        _ivSource = ivSource;
    }

    /// <summary>Starts an encrypted packed stream with a new IV.</summary>
    internal SevenZipAesWriteStream Open(Stream destination) {
        var iv = new byte[SevenZipAes.BlockSize];
        if (_ivSource != null) _ivSource(iv);
        else (_random ??= RandomNumberGenerator.Create()).GetBytes(iv);
        return new SevenZipAesWriteStream(destination, _key, iv);
    }

    public void Dispose() {
        Array.Clear(_key, 0, _key.Length);
        _random?.Dispose();
    }
}
