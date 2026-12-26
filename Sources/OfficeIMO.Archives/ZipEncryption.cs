using System.Text;
using System.Security.Cryptography;
using OfficeIMO.Core.Internal;
using OfficeIMO.Drawing;

namespace OfficeIMO.Archives;

internal enum ZipCipher {
    None,
    ZipCrypto,
    WinZipAes
}

/// <summary>How one ZIP member is protected and compressed, resolved from its central-directory record.</summary>
internal readonly struct ZipMemberScheme {
    internal ZipMemberScheme(ZipCipher cipher, ushort method, int keyLength, bool checksCrc) {
        Cipher = cipher;
        Method = method;
        KeyLength = keyLength;
        ChecksCrc = checksCrc;
    }

    internal ZipCipher Cipher { get; }
    /// <summary>The compression method of the plaintext.</summary>
    internal ushort Method { get; }
    /// <summary>WinZip AES key length in bytes (16, 24 or 32); zero otherwise.</summary>
    internal int KeyLength { get; }
    /// <summary>False for WinZip AES AE-2, which stores no CRC and relies on the authentication code.</summary>
    internal bool ChecksCrc { get; }
    internal bool Encrypted => Cipher != ZipCipher.None;
}

/// <summary>Traditional PKWARE encryption (APPNOTE 6.3.10, section 6.1) and WinZip AES (AE-1 and AE-2) for ZIP members.</summary>
internal static partial class ZipEncryption {
    private const ushort Stored = 0;
    private const ushort Deflate = 8;
    internal const ushort Deflate64 = 9;
    internal const ushort BZip2 = 12;
    internal const ushort Lzma = 14;
    internal const ushort Zstandard = 93;
    internal const ushort Xz = 95;
    internal const ushort Ppmd = 98;
    internal const ushort AesMethod = 99;
    private const ushort AesExtraId = 0x9901;
    internal const int ZipCryptoHeaderLength = 12;
    private const int AesVerifierLength = 2;
    private const int AesMacLength = 10;
    private const int AesIterations = 1000;
    // Encryption flag, data descriptor and UTF-8 names; Deflate also allows its two level-hint bits. Strong encryption
    // (bit 6) and central-directory encryption (bit 13) are outside these two schemes.
    private const ushort EncryptedFlags = 0x0809;

    /// <summary>Resolves the member's scheme, or returns why it cannot be read.</summary>
    internal static ArchiveDiagnostic? Inspect(OfficeArchiveSafety.ZipCentralDirectoryRecord record, out ZipMemberScheme scheme,
        bool allowReadOnlyMethods) {
        scheme = default;
        if ((record.Flags & 1) == 0) {
            if (record.CompressionMethod is not (Stored or Deflate or BZip2 or Zstandard or Xz)
                && !(allowReadOnlyMethods && record.CompressionMethod is Deflate64 or Lzma or Ppmd or (>= 1 and <= 6)))
                return new ArchiveDiagnostic("ZIP_COMPRESSION", "The ZIP member compression method is unsupported.");
            if (!OfficeArchiveSafety.HasSupportedZipFlags(record.SupportFlags, record.CompressionMethod,
                allowZstandard: true, allowBZip2: true, allowDeflate64: allowReadOnlyMethods, allowLzma: allowReadOnlyMethods, allowXz: true, allowLegacy: allowReadOnlyMethods, allowPpmd: allowReadOnlyMethods))
                return new ArchiveDiagnostic("ZIP_FLAGS", "The ZIP member uses unsupported flags.");

            scheme = new ZipMemberScheme(ZipCipher.None, record.CompressionMethod, 0, checksCrc: true);
            return null;
        }
        if ((record.Flags & 0x0040) != 0 || (record.Flags & 0x2000) != 0)
            return new ArchiveDiagnostic("ZIP_ENCRYPTION", "The ZIP member uses PKWARE strong encryption, which is unsupported.");
        ushort method = record.CompressionMethod;
        ZipCipher cipher = ZipCipher.ZipCrypto;
        int keyLength = 0;
        bool checksCrc = true;
        long overhead = ZipCryptoHeaderLength;
        if (method == AesMethod) {
            if (!TryReadAesExtra(record.CentralExtra, out int version, out int strength, out method))
                return new ArchiveDiagnostic("ZIP_AES_EXTRA", "The WinZip AES extra field is missing or malformed.", OfficeDiagnosticSeverity.Error);
            if (version != 1 && version != 2 || strength < 1 || strength > 3)
                return new ArchiveDiagnostic("ZIP_ENCRYPTION", "The ZIP member uses an unknown WinZip AES version or key strength.");
            // AE-2 replaces the CRC with the authentication code and stores zero in its place (WinZip AES specification).
            if (version == 2 && record.Crc32 != 0)
                return new ArchiveDiagnostic("ZIP_AES_EXTRA", "A WinZip AE-2 member stores a nonzero CRC.", OfficeDiagnosticSeverity.Error);
            cipher = ZipCipher.WinZipAes;
            keyLength = 8 * (strength + 1);
            checksCrc = version == 1;
            overhead = keyLength / 2 + AesVerifierLength + AesMacLength;
        }
        if (method != Stored && method != Deflate && !(allowReadOnlyMethods && method == Ppmd))
            return new ArchiveDiagnostic("ZIP_COMPRESSION", "The encrypted ZIP member compression method is unsupported.");
        if ((record.Flags & ~(EncryptedFlags | (method == Deflate ? 0x0006 : 0))) != 0)
            return new ArchiveDiagnostic("ZIP_FLAGS", "The ZIP member uses unsupported flags.");
        if (record.CompressedSize < overhead || method == Stored && record.CompressedSize - overhead != record.UncompressedSize)
            return new ArchiveDiagnostic("ZIP_ENCRYPTED_SIZE", "The encrypted ZIP member is shorter than its encryption header or its sizes disagree.", OfficeDiagnosticSeverity.Error);
        scheme = new ZipMemberScheme(cipher, method, keyLength, checksCrc);
        return null;
    }

    /// <summary>Resolves the member's scheme, throwing <see cref="NotSupportedException"/> or <see cref="InvalidDataException"/>.</summary>
    internal static ZipMemberScheme Describe(OfficeArchiveSafety.ZipCentralDirectoryRecord record, bool allowReadOnlyMethods) {
        ArchiveDiagnostic? problem = Inspect(record, out ZipMemberScheme scheme, allowReadOnlyMethods);
        if (problem == null) return scheme;
        if (problem.Code == "ZIP_AES_EXTRA" || problem.Code == "ZIP_ENCRYPTED_SIZE") throw ArchiveCorruption.Create(problem.Message);
        throw new NotSupportedException(problem.Message);
    }

    /// <summary>Checks the local header and payload range of a member that may be skipped.</summary>
    internal static void Validate(Stream source, OfficeArchiveSafety.ZipCentralDirectoryRecord record, ZipMemberScheme scheme) =>
        ValidatePayload(source, record, scheme, out _);

    internal static long ValidatePayload(Stream source, OfficeArchiveSafety.ZipCentralDirectoryRecord record, ZipMemberScheme scheme,
        out long localEnd, long? nextRecordOffset = null) {
        long payload = OfficeArchiveSafety.ValidateEntryPayload(source, record, scheme.Encrypted, out byte[] localExtra, out localEnd,
            requireZeroLocalCrc: !scheme.ChecksCrc, nextRecordOffset: nextRecordOffset,
            allowZstandard: scheme.Method == Zstandard, allowBZip2: scheme.Method == BZip2, allowDeflate64: scheme.Method == Deflate64,
            allowLzma: scheme.Method == Lzma, allowXz: scheme.Method == Xz, allowLegacy: scheme.Method is >= 1 and <= 6,
            allowPpmd: scheme.Method == Ppmd);
        // The local header must carry the same AES field as the central one, so the two cannot select different
        // versions, key strengths or compression methods.
        if (scheme.Cipher == ZipCipher.WinZipAes
            && (!TryReadAesExtra(localExtra, out int version, out int strength, out ushort method)
                || version != (scheme.ChecksCrc ? 1 : 2) || 8 * (strength + 1) != scheme.KeyLength || method != scheme.Method))
            throw ArchiveCorruption.Create("The local WinZip AES extra field is missing or disagrees with the central directory.");
        return payload;
    }

    /// <summary>Opens the member's decoded plaintext, or its decrypted compressed bytes for PPMd. WinZip AES ciphertext is authenticated before reading.
    /// Deflate framing is verified as the bounded plaintext payload is read to EOF.</summary>
    internal static Stream Open(Stream source, OfficeArchiveSafety.ZipCentralDirectoryRecord record, ZipMemberScheme scheme,
        string? password, string name, CancellationToken token) {
        if (!scheme.Encrypted) {
            long offset = ValidatePayload(source, record, scheme, out _);
            var window = new SeekableReadWindowStream(source, offset, record.CompressedSize, cancellationToken: token);
            return OpenPlaintext(window, scheme, record.UncompressedSize, token);
        }
        if (password == null)
            throw new OfficePasswordException(OfficeLimitOwners.Archives, OfficePasswordFailureReason.Required, $"ZIP member '{name}' is encrypted; supply Password to read it.", item: name);
        long payload = ValidatePayload(source, record, scheme, out _);
        byte[] secret = Encoding.UTF8.GetBytes(password);
        return scheme.Cipher == ZipCipher.ZipCrypto
            ? OpenZipCrypto(source, record, scheme, secret, payload, name, token)
            : OpenWinZipAes(source, record, scheme, secret, payload, name, token);
    }

    private static Stream OpenZipCrypto(Stream source, OfficeArchiveSafety.ZipCentralDirectoryRecord record, ZipMemberScheme scheme,
        byte[] password, long payload, string name, CancellationToken token) {
        var keys = ZipCryptoKeys.Create(password);
        var header = new byte[ZipCryptoHeaderLength];
        using (var window = new SeekableReadWindowStream(source, payload, ZipCryptoHeaderLength, cancellationToken: token))
            ReadExactly(window, header);
        keys.Decrypt(header, 0, header.Length);
        // The last header byte repeats the CRC's high byte; with a data descriptor, writers use the high byte of the
        // modification time instead, so either is accepted there. One byte is all the format offers.
        byte check = header[ZipCryptoHeaderLength - 1];
        bool matches = check == (byte)(record.Crc32 >> 24) || (record.Flags & 8) != 0 && check == (byte)(record.DosTime >> 8);
        if (!matches) throw new OfficePasswordException(OfficeLimitOwners.Archives, OfficePasswordFailureReason.Incorrect, $"The password does not open ZIP member '{name}'.", item: name);
        long start = payload + ZipCryptoHeaderLength, length = record.CompressedSize - ZipCryptoHeaderLength;
        var decrypted = new ZipCryptoStream(new SeekableReadWindowStream(source, start, length, cancellationToken: token), keys);
        return OpenPlaintext(decrypted, scheme, record.UncompressedSize, token);
    }

    private static Stream OpenWinZipAes(Stream source, OfficeArchiveSafety.ZipCentralDirectoryRecord record, ZipMemberScheme scheme,
        byte[] password, long payload, string name, CancellationToken token) {
        int saltLength = scheme.KeyLength / 2;
        var prefix = new byte[saltLength + AesVerifierLength];
        var mac = new byte[AesMacLength];
        long macOffset = payload + record.CompressedSize - AesMacLength;
        using (var window = new SeekableReadWindowStream(source, payload, prefix.Length, cancellationToken: token)) ReadExactly(window, prefix);
        using (var window = new SeekableReadWindowStream(source, macOffset, AesMacLength, cancellationToken: token)) ReadExactly(window, mac);
        var salt = new byte[saltLength];
        Buffer.BlockCopy(prefix, 0, salt, 0, saltLength);
        byte[] derived = DeriveKeys(password, salt, 2 * scheme.KeyLength + AesVerifierLength);
        if (derived[2 * scheme.KeyLength] != prefix[saltLength] || derived[2 * scheme.KeyLength + 1] != prefix[saltLength + 1])
            throw new OfficePasswordException(OfficeLimitOwners.Archives, OfficePasswordFailureReason.Incorrect, $"The password does not open ZIP member '{name}'.", item: name);
        var key = new byte[scheme.KeyLength];
        var macKey = new byte[scheme.KeyLength];
        Buffer.BlockCopy(derived, 0, key, 0, key.Length);
        Buffer.BlockCopy(derived, key.Length, macKey, 0, macKey.Length);
        long start = payload + prefix.Length, length = record.CompressedSize - prefix.Length - AesMacLength;

        // The ciphertext is copied once into private storage and authenticated there, and the plaintext is decrypted
        // from that same copy, so bytes that change in the source after authentication can never be published.
        var ciphertext = new ArchiveSpillStream();
        Stream decrypted;
        try {
            using (var hmac = new HMACSHA1(macKey)) {
                using (var window = new SeekableReadWindowStream(source, start, length, cancellationToken: token)) {
                    var buffer = new byte[81920];
                    while (true) {
                        token.ThrowIfCancellationRequested();
                        int read = window.Read(buffer, 0, buffer.Length);
                        if (read == 0) break;
                        hmac.TransformBlock(buffer, 0, read, null, 0);
                        ciphertext.Write(buffer, 0, read);
                    }
                }
                if (ciphertext.Length != length) throw ArchiveCorruption.Create("The encrypted ZIP member is truncated.");
                hmac.TransformFinalBlock(Array.Empty<byte>(), 0, 0);
                byte[] expected = hmac.Hash!;
                int difference = 0;
                for (int index = 0; index < AesMacLength; index++) difference |= expected[index] ^ mac[index];
                if (difference != 0) throw ArchiveCorruption.Create("ZIP", macOffset, $"the WinZip AES authentication code of '{name}'");
            }
            ciphertext.Position = 0;
            decrypted = new WinZipAesCtrStream(ciphertext, key);
        } catch {
            ciphertext.Dispose();
            throw;
        }
        return OpenPlaintext(decrypted, scheme, record.UncompressedSize, token);
    }

    private static Stream OpenPlaintext(Stream compressed, ZipMemberScheme scheme, long length, CancellationToken token) =>
        scheme.Method switch {
            // The framed decoder reads PPMd data itself.
            Stored or Ppmd => compressed,
            Deflate64 => OfficeDeflateStreamValidator.OpenInflate64Stream(compressed, length, token),
            _ => OfficeDeflateStreamValidator.OpenInflateStream(compressed, length, token)
        };

    internal static long AesWork(OfficeArchiveSafety.ZipCentralDirectoryRecord record) {
        if (record.CompressionMethod != AesMethod || Inspect(record, out ZipMemberScheme scheme, allowReadOnlyMethods: true) != null) return 0;
        // PBKDF2 computes full 20-byte SHA-1 blocks even for the trailing two-byte password verifier.
        int derivation = AesIterations * ((2 * scheme.KeyLength + AesVerifierLength + 19) / 20);
        return record.CompressedSize > long.MaxValue - derivation ? long.MaxValue : record.CompressedSize + derivation;
    }

    private static byte[] DeriveKeys(byte[] password, byte[] salt, int length) {
#if NET8_0_OR_GREATER
        return Rfc2898DeriveBytes.Pbkdf2(password, salt, AesIterations, HashAlgorithmName.SHA1, length);
#else
        using var kdf = new Rfc2898DeriveBytes(password, salt, AesIterations);
        return kdf.GetBytes(length);
#endif
    }

    private static bool TryReadAesExtra(byte[] extra, out int version, out int strength, out ushort method) {
        version = strength = 0;
        method = 0;
        bool found = false;
        int offset = 0;
        for (; offset + 4 <= extra.Length;) {
            ushort id = (ushort)(extra[offset] | extra[offset + 1] << 8);
            int size = extra[offset + 2] | extra[offset + 3] << 8;
            offset += 4;
            if (size > extra.Length - offset) return false;
            if (id == AesExtraId) {
                if (found || size != 7 || extra[offset + 2] != (byte)'A' || extra[offset + 3] != (byte)'E') return false;
                found = true;
                version = extra[offset] | extra[offset + 1] << 8;
                strength = extra[offset + 4];
                method = (ushort)(extra[offset + 5] | extra[offset + 6] << 8);
            }
            offset += size;
        }
        return found && offset == extra.Length;
    }

    private static void ReadExactly(Stream stream, byte[] buffer) {
        for (int offset = 0; offset < buffer.Length;) {
            int read = stream.Read(buffer, offset, buffer.Length - offset);
            if (read == 0) throw ArchiveCorruption.Create("The encrypted ZIP member is truncated.");
            offset += read;
        }
    }

    /// <summary>The three 32-bit keys of traditional PKWARE encryption.</summary>
    internal struct ZipCryptoKeys {
        private uint _key0, _key1, _key2;

        internal static ZipCryptoKeys Create(byte[] password) {
            var keys = new ZipCryptoKeys { _key0 = 0x12345678, _key1 = 0x23456789, _key2 = 0x34567890 };
            foreach (byte value in password) keys.Update(value);
            return keys;
        }

        internal static ZipCryptoKeys CreateRandom() {
            var secret = new byte[32];
            using (var random = RandomNumberGenerator.Create()) random.GetBytes(secret);
            return Create(secret);
        }

        internal void Encrypt(byte[] buffer, int offset, int count) {
            uint key0 = _key0, key1 = _key1, key2 = _key2;
            for (int index = offset, end = offset + count; index < end; index++) {
                uint temp = (key2 | 2) & 0xFFFF;
                byte plain = buffer[index];
                buffer[index] = (byte)(plain ^ (byte)((temp * (temp ^ 1)) >> 8));
                key0 = OfficeCrc32.AppendByte(key0, plain);
                key1 = (key1 + (key0 & 0xFF)) * 134775813 + 1;
                key2 = OfficeCrc32.AppendByte(key2, (byte)(key1 >> 24));
            }
            _key0 = key0; _key1 = key1; _key2 = key2;
        }

        internal void Decrypt(byte[] buffer, int offset, int count) {
            uint key0 = _key0, key1 = _key1, key2 = _key2;
            for (int index = offset, end = offset + count; index < end; index++) {
                uint temp = (key2 | 2) & 0xFFFF;
                byte plain = (byte)(buffer[index] ^ (byte)((temp * (temp ^ 1)) >> 8));
                buffer[index] = plain;
                key0 = OfficeCrc32.AppendByte(key0, plain);
                key1 = (key1 + (key0 & 0xFF)) * 134775813 + 1;
                key2 = OfficeCrc32.AppendByte(key2, (byte)(key1 >> 24));
            }
            _key0 = key0; _key1 = key1; _key2 = key2;
        }

        private void Update(byte value) {
            _key0 = OfficeCrc32.AppendByte(_key0, value);
            _key1 = (_key1 + (_key0 & 0xFF)) * 134775813 + 1;
            _key2 = OfficeCrc32.AppendByte(_key2, (byte)(_key1 >> 24));
        }
    }

    /// <summary>A decrypting view over a seekable ciphertext window. Moving backward restarts the keystream and moving
    /// forward decrypts the skipped bytes. A sequential read keeps its current cipher state.</summary>
    private abstract class DecryptingStream : Stream {
        private readonly Stream _inner;
        private byte[]? _skip;
        private long _position;
        protected DecryptingStream(Stream inner) => _inner = inner;
        public override bool CanRead => true;
        public override bool CanSeek => true;
        public override bool CanWrite => false;
        public override long Length => _inner.Length;
        public override long Position {
            get => _position;
            set {
                if (value < 0) throw new ArgumentOutOfRangeException(nameof(value));
                if (value == _position) return;
                if (value < _position) {
                    _inner.Position = 0;
                    _position = 0;
                    Restart();
                }
                _skip ??= new byte[16 * 1024];
                while (_position < value) {
                    if (Read(_skip, 0, (int)Math.Min(_skip.Length, value - _position)) <= 0) break;
                }
            }
        }
        public override int Read(byte[] buffer, int offset, int count) {
            int read = _inner.Read(buffer, offset, count);
            Transform(buffer, offset, read);
            _position += read;
            return read;
        }
        protected abstract void Transform(byte[] buffer, int offset, int count);
        protected abstract void Restart();
        public override void Flush() { }
        public override long Seek(long offset, SeekOrigin origin) {
            if (origin != SeekOrigin.Begin) throw new NotSupportedException();
            Position = offset;
            return _position;
        }
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
        protected override void Dispose(bool disposing) {
            if (disposing) _inner.Dispose();
            base.Dispose(disposing);
        }
    }

    private sealed class ZipCryptoStream : DecryptingStream {
        private readonly ZipCryptoKeys _initial;
        private ZipCryptoKeys _keys;
        internal ZipCryptoStream(Stream inner, ZipCryptoKeys keys) : base(inner) { _initial = _keys = keys; }
        protected override void Transform(byte[] buffer, int offset, int count) => _keys.Decrypt(buffer, offset, count);
        protected override void Restart() => _keys = _initial;
    }

    /// <summary>AES in counter mode as WinZip defines it: a 128-bit little-endian counter starting at 1 and no nonce.</summary>
    private sealed class WinZipAesCtrStream : DecryptingStream {
        private readonly WinZipAesCounter _cipher;

        internal WinZipAesCtrStream(Stream inner, byte[] key) : base(inner) =>
            _cipher = new WinZipAesCounter(key);

        protected override void Transform(byte[] buffer, int offset, int count) => _cipher.Apply(buffer, offset, count);
        protected override void Restart() => _cipher.Reset();
        protected override void Dispose(bool disposing) {
            if (disposing) _cipher.Dispose();
            base.Dispose(disposing);
        }
    }

    private sealed class WinZipAesCounter : IDisposable {
        private const int BlockBytes = 4096;
        private readonly Aes _aes;
        private readonly ICryptoTransform _encryptor;
        private readonly byte[] _counters = new byte[BlockBytes];
        private readonly byte[] _keystream = new byte[BlockBytes];
        private int _used = BlockBytes;
        private ulong _counter;

        internal WinZipAesCounter(byte[] key) {
            _aes = Aes.Create();
            _aes.Mode = CipherMode.ECB;
            _aes.Padding = PaddingMode.None;
            _aes.Key = key;
            _encryptor = _aes.CreateEncryptor();
        }

        internal void Apply(byte[] buffer, int offset, int count) {
            for (int index = offset, end = offset + count; index < end; index++) {
                if (_used == BlockBytes) Refill();
                buffer[index] ^= _keystream[_used++];
            }
        }

        internal void Reset() {
            _counter = 0;
            _used = BlockBytes;
        }

        private void Refill() {
            for (int block = 0; block < BlockBytes; block += 16) {
                ulong value = ++_counter;
                for (int index = 0; index < 8; index++) _counters[block + index] = (byte)(value >> (8 * index));
            }
            _encryptor.TransformBlock(_counters, 0, BlockBytes, _keystream, 0);
            _used = 0;
        }

        public void Dispose() {
            _encryptor.Dispose();
            _aes.Dispose();
            Array.Clear(_keystream, 0, _keystream.Length);
        }
    }

}
