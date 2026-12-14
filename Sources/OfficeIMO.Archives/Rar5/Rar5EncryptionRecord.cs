using System.Security.Cryptography;
using System.Text;

namespace OfficeIMO.Archives.Rar5;

/// <summary>A structurally verified version-0 encryption record and its independently bounded KDF.</summary>
internal sealed class Rar5EncryptionRecord {
    internal const int MaximumExponent = 16;
    internal const string PasswordRequired = "RAR5_PASSWORD_REQUIRED";
    internal const string PasswordRejected = "RAR5_PASSWORD_REJECTED";
    internal const string CredentialMessage = "The RAR5 member is encrypted. Supply Password to read it.";
    private static readonly UTF8Encoding PasswordEncoding = new(false, true);

    private readonly byte[] _salt;
    private readonly byte[] _verifier;
    private readonly int _rounds;

    private Rar5EncryptionRecord(byte[] salt, byte[] verifier, int rounds, byte[] iv, bool keyedChecksum) {
        _salt = salt;
        _verifier = verifier;
        _rounds = rounds;
        Iv = iv;
        KeyedChecksum = keyedChecksum;
    }

    internal byte[] Iv { get; }
    internal bool KeyedChecksum { get; }
    internal int Work => _rounds + 32;

    internal bool HasSameDerivationParameters(Rar5EncryptionRecord other) =>
        _rounds == other._rounds && _salt.SequenceEqual(other._salt);

    internal bool HasSameKeyMaterial(Rar5EncryptionRecord other) =>
        HasSameDerivationParameters(other) && _verifier.SequenceEqual(other._verifier) && Iv.SequenceEqual(other.Iv);

    // Quick Open carries either the archive verifier or a zero placeholder with a valid verifier digest.
    internal bool HasOpaqueQuickOpenVerifier(Rar5EncryptionRecord archive) =>
        _verifier.SequenceEqual(archive._verifier) || _verifier.Take(8).All(value => value == 0);

    internal static Rar5EncryptionRecord Read(Rar5HeaderReader reader, bool archiveHeader, bool keyedChecksum,
        long offset, string? member) {
        ulong version = reader.Number();
        ulong flags = reader.Number();
        ulong allowed = keyedChecksum ? 3UL : 1UL;
        if (version != 0 || flags != allowed)
            throw new Rar5EncryptionNotSupportedException(offset, member, "The encryption version or flags are outside the supported profile.");
        int exponent = reader.Byte();
        if (exponent > MaximumExponent)
            throw new Rar5EncryptionNotSupportedException(offset, member,
                FormattableString.Invariant($"The RAR5 key derivation exponent exceeds {MaximumExponent}."));
        byte[] salt = reader.Bytes(16);
        byte[] iv = archiveHeader ? Array.Empty<byte>() : reader.Bytes(16);
        byte[] verifier = reader.Bytes(12);
        reader.Finish();
        using var sha = SHA256.Create();
        byte[] digest = sha.ComputeHash(verifier, 0, 8);
        if (!Matches(verifier, 8, digest, 4))
            throw new ArchiveCorruptionException("The RAR5 password verifier digest does not match.");
        return new Rar5EncryptionRecord(salt, verifier, 1 << exponent, iv, (flags & 2) != 0);
    }

    internal Keys Derive(string? password, string? member, long offset, CancellationToken token) {
        token.ThrowIfCancellationRequested();
        if (password == null) throw MissingPassword(member, offset);
        if (password.IndexOf('\0') >= 0)
            throw new ArgumentException("RAR5 passwords must not contain a NUL character.");
        byte[] passwordBytes;
        try { passwordBytes = PasswordEncoding.GetBytes(password); }
        catch (EncoderFallbackException error) { throw new ArgumentException("A RAR5 password must be valid Unicode.", error); }

        var firstInput = new byte[20];
        Buffer.BlockCopy(_salt, 0, firstInput, 0, _salt.Length);
        firstInput[19] = 1;
        var previous = new byte[32];
        var next = new byte[32];
        var combined = new byte[32];
        var key = new byte[32];
        var checksumKey = new byte[32];
        var check = new byte[8];
        bool verified = false;
        try {
            using var hmac = new HMACSHA256(passwordBytes);
            Compute(hmac, firstInput, previous);
            Buffer.BlockCopy(previous, 0, combined, 0, previous.Length);
            for (int round = 1; round <= Work; round++) {
                if ((round & 255) == 0) token.ThrowIfCancellationRequested();
                if (round > 1) {
                    Compute(hmac, previous, next);
                    (next, previous) = (previous, next);
                    for (int i = 0; i < combined.Length; i++) combined[i] ^= previous[i];
                }
                if (round == _rounds) Buffer.BlockCopy(combined, 0, key, 0, key.Length);
                if (round == _rounds + 16) Buffer.BlockCopy(combined, 0, checksumKey, 0, checksumKey.Length);
            }
            token.ThrowIfCancellationRequested();
            for (int i = 0; i < combined.Length; i++) check[i & 7] ^= combined[i];
            if (!Matches(_verifier, 0, check, check.Length))
                throw new OfficePasswordException(OfficeLimitOwners.Archives, OfficePasswordFailureReason.Incorrect,
                    FormattableString.Invariant($"The supplied Password does not open the RAR5 record at byte offset {offset}."), item: member);
            verified = true;
            return new Keys(key, checksumKey);
        } finally {
            Clear(passwordBytes);
            Clear(previous);
            Clear(next);
            Clear(combined);
            Clear(check);
            if (!verified) {
                Clear(key);
                Clear(checksumKey);
            }
        }
    }

    internal static OfficePasswordException MissingPassword(string? member, long? offset = null) =>
        new(OfficeLimitOwners.Archives, OfficePasswordFailureReason.Required, member == null
            ? FormattableString.Invariant($"The RAR5 headers at byte offset {offset} are encrypted. Supply Password to open the archive.")
            : CredentialMessage, item: member);

    private static void Compute(HMACSHA256 hmac, byte[] input, byte[] output) {
#if NET8_0_OR_GREATER
        if (!hmac.TryComputeHash(input, output, out int count) || count != output.Length)
            throw new CryptographicException("Could not derive the RAR5 encryption key.");
#else
        byte[] digest = hmac.ComputeHash(input);
        Buffer.BlockCopy(digest, 0, output, 0, output.Length);
        Clear(digest);
#endif
    }

    internal static uint KeyedCrc(uint crc, byte[] key) {
        byte[] data = { (byte)crc, (byte)(crc >> 8), (byte)(crc >> 16), (byte)(crc >> 24) };
        byte[] transformed = KeyedHash(data, key);
        uint folded = 0;
        for (int i = 0; i < transformed.Length; i += 4) folded ^= Rar5HeaderReader.UInt32At(transformed, i);
        return folded;
    }

    internal static bool MatchesKeyedHash(byte[] expected, byte[] hash, byte[] key) {
        byte[] actual = KeyedHash(hash, key);
        return expected.Length == actual.Length && Matches(expected, 0, actual, actual.Length);
    }

    private static byte[] KeyedHash(byte[] hash, byte[] key) {
        using var hmac = new HMACSHA256(key);
        return hmac.ComputeHash(hash);
    }

    private static bool Matches(byte[] left, int start, byte[] right, int count) {
        int difference = 0;
        for (int i = 0; i < count; i++) difference |= left[start + i] ^ right[i];
        return difference == 0;
    }

    internal static void Clear(byte[] data) => Array.Clear(data, 0, data.Length);

    internal sealed class Keys : IDisposable {
        internal Keys(byte[] aesKey, byte[] checksumKey) {
            AesKey = aesKey;
            ChecksumKey = checksumKey;
        }

        internal byte[] AesKey { get; }
        internal byte[] ChecksumKey { get; }

        public void Dispose() {
            Clear(AesKey);
            Clear(ChecksumKey);
        }
    }
}
