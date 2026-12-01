using System.Security.Cryptography;

namespace OfficeIMO.Archives.SevenZip;

/// <summary>One 7z AES-256-CBC descriptor and its bounded SHA-256 key schedule.</summary>
internal sealed class SevenZipAes {
    internal const int MethodId = 0x06f10701;
    internal const string PasswordRequired = "7Z_PASSWORD_REQUIRED";
    internal const string PasswordRejected = "7Z_PASSWORD_REJECTED";
    private const int DirectPower = 63;
    private const int MaximumPower = 20;
    private const int MaximumPasswordCodeUnits = 1024;
    private readonly int _power;
    private readonly byte[] _salt;
    private readonly byte[] _iv;
    private readonly string _saltId;
    private (int Power, string Salt) KeyId => (_power, _saltId);

    internal SevenZipAes(byte[] properties) {
        _power = properties.Length == 0 ? 0 : properties[0] & 63;
        int saltLength = 0, ivLength = 0;
        int prefix = Math.Min(1, properties.Length);
        if (properties.Length > 0 && (properties[0] & 0xc0) != 0) {
            if (properties.Length < 2) throw SevenZipInput.Invalid("The 7z AES properties are truncated.");
            prefix = 2;
            saltLength = (properties[0] >> 7) + (properties[1] >> 4);
            ivLength = ((properties[0] >> 6) & 1) + (properties[1] & 15);
        }
        if (properties.Length != prefix + saltLength + ivLength)
            throw SevenZipInput.Invalid("The 7z AES property lengths are inconsistent.");
        _salt = new byte[saltLength];
        _iv = new byte[16];
        Buffer.BlockCopy(properties, prefix, _salt, 0, saltLength);
        Buffer.BlockCopy(properties, prefix + saltLength, _iv, 0, ivLength);
        _saltId = Convert.ToBase64String(_salt);
    }

    internal static void ValidateExtent(long packed, long unpacked) {
        if (packed % 16 != 0 || unpacked > packed || packed - unpacked >= 16)
            throw SevenZipInput.Invalid("The 7z AES ciphertext does not match the declared padded length.");
    }

    internal long UncachedKeyWork(ArchiveBlockBudget budget, ISet<(int Power, string Salt)>? plannedKeys) {
        string? password = budget.SevenZipPassword;
        // Actual open verifies the stored pack before enforcing password and KDF parameter limits.
        if (password == null || password.Length > MaximumPasswordCodeUnits || (_power > MaximumPower && _power != DirectPower)
            || budget.FindSevenZipKey(KeyId) != null || plannedKeys?.Add(KeyId) == false) return 0;
        var (rounds, bytes) = KeyCost(password.Length);
        return rounds + bytes;
    }

    internal Stream Open(Stream ciphertext, long length, string? password, string subject, ArchiveBlockBudget budget,
        CancellationToken token) {
        token.ThrowIfCancellationRequested();
        if (password == null) throw MissingPassword(subject);
        byte[] key = budget.FindSevenZipKey(KeyId) ?? CacheKey(password, budget, token);
        token.ThrowIfCancellationRequested();
        return new SevenZipAesReadStream(ciphertext, length, key, _iv, token);
    }

    private byte[] CacheKey(string password, ArchiveBlockBudget budget, CancellationToken token) {
        ArchiveLimits.Check(password.Length, MaximumPasswordCodeUnits, "MaxSevenZipPasswordCodeUnits");
        if (_power != DirectPower) ArchiveLimits.Check(_power, MaximumPower, "MaxSevenZipAesKdfPower");
        var (rounds, bytes) = KeyCost(password.Length);
        budget.ChargeSevenZipKey(rounds, bytes);
        token.ThrowIfCancellationRequested();
        byte[] key = DeriveKey(password, rounds, token);
        try {
            token.ThrowIfCancellationRequested();
            budget.RememberSevenZipKey(KeyId, key);
            return key;
        } catch {
            Array.Clear(key, 0, key.Length);
            throw;
        }
    }

    internal static ArchivePasswordException MissingPassword(string subject) =>
        new(subject, false, "The 7z member or encoded header is encrypted. Supply SevenZipPassword to read it.");

    internal static ArchivePasswordException Unverified(string subject) =>
        new(subject, true, "The encrypted 7z member or encoded header could not be decoded or verified.");

    private (int Rounds, long Bytes) KeyCost(int passwordLength) {
        if (_power == DirectPower) return (0, 32);
        int rounds = 1 << _power;
        return (rounds, checked((long)rounds * (_salt.Length + 2 * passwordLength + 8)));
    }

    private byte[] DeriveKey(string password, int rounds, CancellationToken token) {
        if (rounds == 0) {
            var direct = new byte[32];
            Buffer.BlockCopy(_salt, 0, direct, 0, _salt.Length);
            WriteCodeUnits(password, direct, _salt.Length, direct.Length - _salt.Length);
            return direct;
        }

        int stride = _salt.Length + 2 * password.Length + 8;
        int records = Math.Min(rounds, (64 * 1024) / stride);
        var buffer = new byte[records * stride];
        try {
            Buffer.BlockCopy(_salt, 0, buffer, 0, _salt.Length);
            WriteCodeUnits(password, buffer, _salt.Length, 2 * password.Length);
            for (int record = 1; record < records; record++)
                Buffer.BlockCopy(buffer, 0, buffer, record * stride, stride - 8);

            using var hash = IncrementalHash.CreateHash(HashAlgorithmName.SHA256);
            for (int first = 0; first < rounds; first += records) {
                token.ThrowIfCancellationRequested();
                int count = Math.Min(records, rounds - first);
                for (int record = 0; record < count; record++) {
                    ulong counter = (ulong)(first + record);
                    int offset = (record + 1) * stride - 8;
                    for (int octet = 0; octet < 8; octet++) buffer[offset + octet] = (byte)(counter >> (8 * octet));
                }
                hash.AppendData(buffer, 0, count * stride);
            }
            return hash.GetHashAndReset();
        } finally {
            Array.Clear(buffer, 0, buffer.Length);
        }
    }

    private static void WriteCodeUnits(string password, byte[] destination, int offset, int maximumBytes) {
        int count = Math.Min(2 * password.Length, maximumBytes);
        for (int index = 0; index < count; index++)
            destination[offset + index] = (byte)(password[index / 2] >> ((index & 1) * 8));
    }
}
