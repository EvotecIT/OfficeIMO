using System.Security.Cryptography;
using System.Text;

namespace OfficeIMO.Archives;

internal static partial class ZipEncryption {
    internal static void WriteAesExtra(LittleEndianWriter header, ushort method) =>
        header.UInt16(AesExtraId).UInt16(7).UInt16(2).UInt16(0x4541).Bytes(new byte[] { 3 }).UInt16(method);

    /// <summary>Writes one AE-2 member as a random salt, password verifier, ciphertext and truncated HMAC.</summary>
    internal sealed class WinZipAesOutput : Stream {
        private const int KeyLength = 32;
        private readonly Stream _inner;
        private readonly WinZipAesCounter _cipher;
        private readonly HMACSHA1 _hmac;
        private readonly byte[] _buffer = new byte[65536];
        private bool _finished;

        internal WinZipAesOutput(Stream destination, string password) {
            _inner = destination;
            var salt = new byte[KeyLength / 2];
            using (var random = RandomNumberGenerator.Create()) random.GetBytes(salt);
            byte[] secret = Encoding.UTF8.GetBytes(password);
            var key = new byte[KeyLength];
            var macKey = new byte[KeyLength];
            byte[]? derived = null;
            try {
                derived = DeriveKeys(secret, salt, 2 * KeyLength + AesVerifierLength);
                Buffer.BlockCopy(derived, 0, key, 0, KeyLength);
                Buffer.BlockCopy(derived, KeyLength, macKey, 0, KeyLength);
                destination.Write(salt, 0, salt.Length);
                destination.Write(derived, 2 * KeyLength, AesVerifierLength);
                _hmac = new HMACSHA1(macKey);
                try { _cipher = new WinZipAesCounter(key); }
                catch { _hmac.Dispose(); throw; }
            } finally {
                Array.Clear(secret, 0, secret.Length);
                Array.Clear(key, 0, key.Length);
                Array.Clear(macKey, 0, macKey.Length);
                if (derived != null) Array.Clear(derived, 0, derived.Length);
            }
        }

        internal void Finish() {
            if (_finished) return;
            _finished = true;
            _hmac.TransformFinalBlock(Array.Empty<byte>(), 0, 0);
            _inner.Write(_hmac.Hash!, 0, AesMacLength);
        }

        public override void Write(byte[] buffer, int offset, int count) {
            if (_finished) throw new InvalidOperationException("The encrypted ZIP member is complete.");
            while (count > 0) {
                int chunk = Math.Min(count, _buffer.Length);
                Buffer.BlockCopy(buffer, offset, _buffer, 0, chunk);
                _cipher.Apply(_buffer, 0, chunk);
                _hmac.TransformBlock(_buffer, 0, chunk, null, 0);
                _inner.Write(_buffer, 0, chunk);
                offset += chunk;
                count -= chunk;
            }
        }

        public override bool CanRead => false;
        public override bool CanSeek => false;
        public override bool CanWrite => !_finished;
        public override long Length => throw new NotSupportedException();
        public override long Position { get => throw new NotSupportedException(); set => throw new NotSupportedException(); }
        public override void Flush() => _inner.Flush();
        public override int Read(byte[] buffer, int offset, int count) => throw new NotSupportedException();
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
        protected override void Dispose(bool disposing) {
            if (disposing) {
                _finished = true;
                _cipher.Dispose();
                _hmac.Dispose();
                Array.Clear(_buffer, 0, _buffer.Length);
            }
            base.Dispose(disposing);
        }
    }
}
