using System.Security.Cryptography;

namespace OfficeIMO.Archives.SevenZip;

/// <summary>One 7z AES-256-CBC descriptor and its bounded SHA-256 key schedule.</summary>
internal sealed class SevenZipAes {
    internal const int MethodId = 0x06f10701;
    internal const string PasswordRequired = "7Z_PASSWORD_REQUIRED";
    internal const string PasswordRejected = "7Z_PASSWORD_REJECTED";
    /// <summary>The SHA-256 cycles power the writer uses, matching the reference producer.</summary>
    internal const int WriterPower = 19;
    internal const int BlockSize = 16;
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

    /// <summary>Spells Power <see cref="WriterPower"/>, no salt and a full 16-byte stored IV.</summary>
    internal static byte[] WriterProperties(byte[] iv) {
        if (iv.Length != BlockSize) throw new ArgumentException("A 16-byte IV is required.", nameof(iv));
        var properties = new byte[2 + BlockSize];
        properties[0] = 0x40 | WriterPower; // The IV add-one bit with the power.
        properties[1] = BlockSize - 1; // No salt; the IV nibble adds 15 to the add-one bit.
        Buffer.BlockCopy(iv, 0, properties, 2, BlockSize);
        return properties;
    }

    /// <summary>Refuses a writer password whose key schedule this reader would reject under its derivation budget.</summary>
    internal static void ValidateWriterPassword(string password, string parameterName) {
        var (rounds, bytes) = KeyCost(WriterPower, 0, password.Length);
        if (password.Length > MaximumPasswordCodeUnits || rounds > ArchiveBlockBudget.MaximumSevenZipKdfRounds
            || bytes > ArchiveBlockBudget.MaximumSevenZipKdfBytes)
            throw new ArgumentException("The 7z password is too long for the AES key derivation readers accept.", parameterName);
    }

    /// <summary>Derives the writer's key once; callers clear it when the archive is written.</summary>
    internal static byte[] DeriveWriterKey(string password, CancellationToken token) =>
        DeriveKey(password, Array.Empty<byte>(), KeyCost(WriterPower, 0, password.Length).Rounds, token);

    internal static void ValidateExtent(long packed, long unpacked) {
        if (packed % 16 != 0 || unpacked > packed || packed - unpacked >= 16)
            throw SevenZipInput.Invalid("The 7z AES ciphertext does not match the declared padded length.");
    }

    internal long UncachedKeyWork(ArchiveBlockBudget budget, ISet<(int Power, string Salt)>? plannedKeys) {
        string? password = budget.SevenZipPassword;
        // Actual open verifies the stored pack before enforcing password and KDF parameter limits.
        if (password == null || password.Length > MaximumPasswordCodeUnits || (_power > MaximumPower && _power != DirectPower)
            || budget.FindSevenZipKey(KeyId) != null || plannedKeys?.Add(KeyId) == false) return 0;
        var (rounds, bytes) = KeyCost(_power, _salt.Length, password.Length);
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
        var (rounds, bytes) = KeyCost(_power, _salt.Length, password.Length);
        budget.ChargeSevenZipKey(rounds, bytes);
        token.ThrowIfCancellationRequested();
        byte[] key = DeriveKey(password, _salt, rounds, token);
        try {
            token.ThrowIfCancellationRequested();
            budget.RememberSevenZipKey(KeyId, key);
            return key;
        } catch {
            Array.Clear(key, 0, key.Length);
            throw;
        }
    }

    internal static OfficePasswordException MissingPassword(string subject) =>
        new(OfficeLimitOwners.Archives, OfficePasswordFailureReason.Required,
            "The 7z member or encoded header is encrypted. Supply Password to read it.", item: subject);

    internal static OfficePasswordException Unverified(string subject) =>
        new(OfficeLimitOwners.Archives, OfficePasswordFailureReason.Incorrect,
            "The encrypted 7z member or encoded header could not be decoded or verified.", item: subject);

    private static (int Rounds, long Bytes) KeyCost(int power, int saltLength, int passwordLength) {
        if (power == DirectPower) return (0, 32);
        int rounds = 1 << power;
        return (rounds, checked((long)rounds * (saltLength + 2L * passwordLength + 8)));
    }

    private static byte[] DeriveKey(string password, byte[] salt, int rounds, CancellationToken token) {
        if (rounds == 0) {
            var direct = new byte[32];
            Buffer.BlockCopy(salt, 0, direct, 0, salt.Length);
            WriteCodeUnits(password, direct, salt.Length, direct.Length - salt.Length);
            return direct;
        }

        int stride = salt.Length + 2 * password.Length + 8;
        int records = Math.Min(rounds, (64 * 1024) / stride);
        var buffer = new byte[records * stride];
        try {
            Buffer.BlockCopy(salt, 0, buffer, 0, salt.Length);
            WriteCodeUnits(password, buffer, salt.Length, 2 * password.Length);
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
