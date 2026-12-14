using System.Security.Cryptography;
using OfficeIMO.Security;

namespace OfficeIMO.Pdf;

#pragma warning disable CA1850 // Static HashData is unavailable on netstandard2.0 and net472.
internal sealed partial class PdfStandardSecurityHandler {
    private static PdfStandardSecurityHandler CreateModern(
        PdfDictionary encryptionDictionary,
        string? password,
        bool passwordWasSupplied,
        int revision,
        int version,
        IOfficeAesCryptographyProvider? aesCryptographyProvider,
        CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        // Acrobat X/XI pad /O and /U beyond 48 bytes; ISO 32000-2 defines only the first 48 (hash, validation salt, key salt).
        byte[] ownerEntry = TruncateModernEntry(GetRequiredBytes(encryptionDictionary, "O"));
        byte[] userEntry = TruncateModernEntry(GetRequiredBytes(encryptionDictionary, "U"));
        byte[] ownerEncryptedFileKey = GetRequiredBytes(encryptionDictionary, "OE");
        byte[] userEncryptedFileKey = GetRequiredBytes(encryptionDictionary, "UE");
        byte[] encryptedPermissions = GetRequiredBytes(encryptionDictionary, "Perms");
        int permissions = GetRequiredPermissions(encryptionDictionary);
        bool encryptMetadata = encryptionDictionary.Get<PdfBoolean>("EncryptMetadata")?.Value ?? true;
        ValidateModernEntries(ownerEntry, userEntry, ownerEncryptedFileKey, userEncryptedFileKey, encryptedPermissions);
        IReadOnlyList<byte[]> candidates = PdfModernPasswordNormalizer.GetAuthenticationCandidates(passwordWasSupplied ? password ?? string.Empty : string.Empty, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();

        byte[]? fileKey = null;
        PdfPasswordAuthenticationRole authenticationRole = PdfPasswordAuthenticationRole.None;
        // Every candidate is tried as the owner password before any as the user password, so an owner password that
        // differs from the user password only in characters SASLprep removes still authenticates as the owner.
        foreach (byte[] passwordBytes in candidates) {
            fileKey = TryAuthenticateModernOwner(
                passwordBytes,
                ownerEntry,
                ownerEncryptedFileKey,
                userEntry,
                revision,
                aesCryptographyProvider,
                cancellationToken);
            cancellationToken.ThrowIfCancellationRequested();
            if (fileKey is not null) {
                authenticationRole = PdfPasswordAuthenticationRole.Owner;
                break;
            }
        }

        if (fileKey is null) {
            foreach (byte[] passwordBytes in candidates) {
                fileKey = TryAuthenticateModernUser(
                    passwordBytes,
                    userEntry,
                    userEncryptedFileKey,
                    revision,
                    aesCryptographyProvider,
                    cancellationToken);
                cancellationToken.ThrowIfCancellationRequested();
                if (fileKey is not null) {
                    authenticationRole = PdfPasswordAuthenticationRole.User;
                    break;
                }
            }
        }

        cancellationToken.ThrowIfCancellationRequested();
        PdfCryptMethod streamMethod = ResolveCryptMethod(encryptionDictionary, "StmF", version);
        PdfCryptMethod stringMethod = ResolveCryptMethod(encryptionDictionary, "StrF", version);
        if (fileKey is null) {
            if (CanOpenWithoutFileKey(encryptionDictionary, version, streamMethod, stringMethod)) {
                return new PdfStandardSecurityHandler(Array.Empty<byte>(), revision, 32, streamMethod, stringMethod, encryptMetadata,
                    PdfPasswordAuthenticationRole.None, aesCryptographyProvider).WithCryptFilters(encryptionDictionary, version).WithoutFileKey();
            }

            if (!passwordWasSupplied) {
                throw new OfficePasswordException(OfficeLimitOwners.Pdf, OfficePasswordFailureReason.Required, "Encrypted PDF requires a password.");
            }

            throw new OfficePasswordException(OfficeLimitOwners.Pdf, OfficePasswordFailureReason.Incorrect, "The supplied PDF password is invalid.");
        }

        cancellationToken.ThrowIfCancellationRequested();
        ValidateModernPermissions(fileKey, encryptedPermissions, permissions, encryptMetadata, aesCryptographyProvider);
        return new PdfStandardSecurityHandler(
            fileKey,
            revision,
            32,
            streamMethod,
            stringMethod,
            encryptMetadata,
            authenticationRole,
            aesCryptographyProvider).WithCryptFilters(encryptionDictionary, version);
    }

    private static byte[]? TryAuthenticateModernUser(
        byte[] password,
        byte[] userEntry,
        byte[] encryptedFileKey,
        int revision,
        IOfficeAesCryptographyProvider? aesCryptographyProvider,
        CancellationToken cancellationToken) {
        byte[] validationHash = ComputeModernHash(
            password,
            SliceModern(userEntry, 32, 40),
            Array.Empty<byte>(),
            revision,
            aesCryptographyProvider,
            cancellationToken);
        if (!StartsWith(userEntry, validationHash, 32)) {
            return null;
        }

        byte[] key = ComputeModernHash(
            password,
            SliceModern(userEntry, 40, 48),
            Array.Empty<byte>(),
            revision,
            aesCryptographyProvider,
            cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        return DecryptAes256NoPadding(key, encryptedFileKey, aesCryptographyProvider);
    }

    private static byte[]? TryAuthenticateModernOwner(
        byte[] password,
        byte[] ownerEntry,
        byte[] encryptedFileKey,
        byte[] userEntry,
        int revision,
        IOfficeAesCryptographyProvider? aesCryptographyProvider,
        CancellationToken cancellationToken) {
        byte[] validationHash = ComputeModernHash(
            password,
            SliceModern(ownerEntry, 32, 40),
            userEntry,
            revision,
            aesCryptographyProvider,
            cancellationToken);
        if (!StartsWith(ownerEntry, validationHash, 32)) {
            return null;
        }

        byte[] key = ComputeModernHash(
            password,
            SliceModern(ownerEntry, 40, 48),
            userEntry,
            revision,
            aesCryptographyProvider,
            cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        return DecryptAes256NoPadding(key, encryptedFileKey, aesCryptographyProvider);
    }

    private static byte[] ComputeModernHash(
        byte[] password,
        byte[] salt,
        byte[] userEntry,
        int revision,
        IOfficeAesCryptographyProvider? aesCryptographyProvider,
        CancellationToken cancellationToken) =>
        revision == 5
            ? Sha256Modern(PdfObjectBytes.Concat(password, salt, userEntry))
            : ComputeRevision6HashModern(password, salt, userEntry, aesCryptographyProvider, cancellationToken);

    private static byte[] ComputeRevision6HashModern(
        byte[] password,
        byte[] salt,
        byte[] userEntry,
        IOfficeAesCryptographyProvider? aesCryptographyProvider,
        CancellationToken cancellationToken) {
        byte[] key = Sha256Modern(PdfObjectBytes.Concat(password, salt, userEntry));
        int round = 0;
        byte lastByte;
        do {
            cancellationToken.ThrowIfCancellationRequested();
            byte[] block = PdfObjectBytes.Concat(password, key, userEntry);
            var repeated = new byte[block.Length * 64];
            for (int i = 0; i < 64; i++) {
                Buffer.BlockCopy(block, 0, repeated, i * block.Length, block.Length);
            }

            byte[] aesKey = SliceModern(key, 0, 16);
            byte[] iv = SliceModern(key, 16, 32);
            byte[] encrypted = TransformAesCbcNoPadding(aesKey, iv, repeated, encrypt: true, aesCryptographyProvider);
            cancellationToken.ThrowIfCancellationRequested();
            int selector = 0;
            for (int i = 0; i < 16; i++) {
                selector = ((selector << 8) + encrypted[i]) % 3;
            }

            key = selector == 0 ? Sha256Modern(encrypted) : selector == 1 ? Sha384Modern(encrypted) : Sha512Modern(encrypted);
            lastByte = encrypted[encrypted.Length - 1];
            round++;
        } while (round < 64 || lastByte > round - 32);

        return SliceModern(key, 0, 32);
    }

    private static byte[] DecryptAes256NoPadding(
        byte[] key,
        byte[] data,
        IOfficeAesCryptographyProvider? aesCryptographyProvider) =>
        TransformAesCbcNoPadding(key, new byte[16], data, encrypt: false, aesCryptographyProvider);

    private static byte[] TransformAesCbcNoPadding(
        byte[] key,
        byte[] iv,
        byte[] data,
        bool encrypt,
        IOfficeAesCryptographyProvider? aesCryptographyProvider) =>
        encrypt
            ? PdfAesCryptography.EncryptNoPadding(key, iv, data, aesCryptographyProvider)
            : PdfAesCryptography.DecryptNoPadding(key, iv, data, aesCryptographyProvider);

    private static void ValidateModernPermissions(
        byte[] fileKey,
        byte[] encrypted,
        int permissions,
        bool encryptMetadata,
        IOfficeAesCryptographyProvider? aesCryptographyProvider) {
        // The PDF permissions entry is exactly one AES block, so CBC with a zero IV is equivalent to ECB here.
        byte[] plain = TransformAesCbcNoPadding(
            fileKey,
            new byte[16],
            encrypted,
            encrypt: false,
            aesCryptographyProvider);
        int storedPermissions = plain[0] | (plain[1] << 8) | (plain[2] << 16) | (plain[3] << 24);
        bool markerValid = plain[9] == (byte)'a' && plain[10] == (byte)'d' && plain[11] == (byte)'b';
        bool metadataValid = plain[8] == (encryptMetadata ? (byte)'T' : (byte)'F');
        if (storedPermissions != permissions || !markerValid || !metadataValid) {
            throw new PdfUnsupportedEncryptionException("AES-256 Standard security permissions validation failed.");
        }
    }

    private static void ValidateModernEntries(byte[] owner, byte[] user, byte[] ownerKey, byte[] userKey, byte[] permissions) {
        if (owner.Length != 48 || user.Length != 48 || ownerKey.Length != 32 || userKey.Length != 32 || permissions.Length != 16) {
            throw new PdfUnsupportedEncryptionException("AES-256 Standard security dictionary entries have invalid lengths.");
        }
    }

    private static byte[] TruncateModernEntry(byte[] entry) => entry.Length > 48 ? SliceModern(entry, 0, 48) : entry;

    private static byte[] SliceModern(byte[] value, int start, int end) {
        var result = new byte[end - start];
        Buffer.BlockCopy(value, start, result, 0, result.Length);
        return result;
    }

    private static byte[] Sha256Modern(byte[] data) {
        using SHA256 sha = SHA256.Create();
        return sha.ComputeHash(data);
    }

    private static byte[] Sha384Modern(byte[] data) {
        using SHA384 sha = SHA384.Create();
        return sha.ComputeHash(data);
    }

    private static byte[] Sha512Modern(byte[] data) {
        using SHA512 sha = SHA512.Create();
        return sha.ComputeHash(data);
    }
}
#pragma warning restore CA1850
