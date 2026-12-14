using System.Security.Cryptography;

namespace OfficeIMO.Core.Internal {
    // ECMA-376 Standard encryption (MS-OFFCRYPTO 2.3.4.5 to 2.3.4.9): a binary EncryptionInfo with an AES
    // CryptoAPI header, a SHA-1 password key with 50,000 iterations, and an AES-ECB package. Read only; packages
    // are always written with Agile encryption.
    internal static partial class OfficeEncryption {
        private const uint StandardCryptoApiFlag = 0x04;
        private const uint StandardExternalFlag = 0x10;
        private const uint StandardAesFlag = 0x20;
        private const int StandardSpinCount = 50000;
        private const int StandardSaltSize = 16;
        private const int StandardVerifierHashSize = 20;
        private const int StandardEncryptedVerifierHashSize = 32;

        /// <summary>Whether the EncryptionInfo version is one Standard encryption uses (2.2, 3.2 or 4.2).</summary>
        private static bool IsStandardEncryptionInfo(byte[] encryptionInfo) {
            if (encryptionInfo.Length < 4) return false;
            ushort major = ReadUInt16(encryptionInfo, 0);
            return ReadUInt16(encryptionInfo, 2) == 2 && major >= 2 && major <= 4;
        }

        private static byte[] DecryptStandardPackage(byte[] encryptionInfo, byte[] encryptedPackage, string password,
            CancellationToken cancellationToken, long? maximumDecryptedPackageBytes, string owner) {
            StandardDescriptor descriptor = StandardDescriptor.Parse(encryptionInfo);
            byte[]? key = null;
            try {
                key = DeriveStandardKey(password, descriptor, cancellationToken);
                VerifyStandardPassword(descriptor, key, owner);
                return DecryptStandardPayload(encryptedPackage, key, cancellationToken, maximumDecryptedPackageBytes);
            } finally {
                Clear(key);
            }
        }

        // MS-OFFCRYPTO 2.3.4.7: the iterated SHA-1 hash, the block 0 hash, then the 0x36 and 0x5C derivations.
        private static byte[] DeriveStandardKey(string password, StandardDescriptor descriptor, CancellationToken cancellationToken) {
            byte[]? passwordHash = null;
            byte[]? finalHash = null;
            byte[]? inner = null;
            byte[]? outer = null;
            byte[]? innerHash = null;
            byte[]? outerHash = null;
            try {
                passwordHash = DerivePasswordHash(password, descriptor.Salt, StandardSpinCount, "SHA1", cancellationToken);
                byte[] blockInput = Concat(passwordHash, UInt32Bytes(0));
                finalHash = Hash(blockInput, "SHA1");
                Clear(blockInput);
                inner = new byte[64];
                outer = new byte[64];
                for (int index = 0; index < 64; index++) {
                    byte hashByte = index < finalHash.Length ? finalHash[index] : (byte)0;
                    inner[index] = (byte)(0x36 ^ hashByte);
                    outer[index] = (byte)(0x5C ^ hashByte);
                }
                innerHash = Hash(inner, "SHA1");
                outerHash = Hash(outer, "SHA1");
                byte[] key = new byte[descriptor.KeyBits / 8];
                int fromInner = Math.Min(innerHash.Length, key.Length);
                Buffer.BlockCopy(innerHash, 0, key, 0, fromInner);
                Buffer.BlockCopy(outerHash, 0, key, fromInner, key.Length - fromInner);
                return key;
            } finally {
                Clear(passwordHash, finalHash, inner, outer, innerHash, outerHash);
            }
        }

        // MS-OFFCRYPTO 2.3.4.9: the SHA-1 hash of the decrypted verifier must match the decrypted verifier hash.
        private static void VerifyStandardPassword(StandardDescriptor descriptor, byte[] key, string owner) {
            byte[]? verifier = null;
            byte[]? verifierHash = null;
            byte[]? expectedHash = null;
            try {
                verifier = DecryptAesEcb(descriptor.EncryptedVerifier, 0, descriptor.EncryptedVerifier.Length, key);
                verifierHash = DecryptAesEcb(descriptor.EncryptedVerifierHash, 0, descriptor.EncryptedVerifierHash.Length, key);
                expectedHash = Hash(verifier, "SHA1");
                if (!ConstantTimeEquals(expectedHash, 0, verifierHash, 0, StandardVerifierHashSize)) {
                    throw new OfficePasswordException(owner, OfficePasswordFailureReason.Incorrect);
                }
            } finally {
                Clear(verifier, verifierHash, expectedHash);
            }
        }

        private static byte[] DecryptStandardPayload(byte[] encryptedPackage, byte[] key, CancellationToken cancellationToken,
            long? maximumDecryptedPackageBytes) {
            cancellationToken.ThrowIfCancellationRequested();
            if (encryptedPackage.Length < 8) {
                throw new InvalidDataException("EncryptedPackage stream is too small.");
            }

            ulong packageSize = ReadUInt64(encryptedPackage, 0);
            if (maximumDecryptedPackageBytes.HasValue && packageSize > unchecked((ulong)maximumDecryptedPackageBytes.Value)) {
                throw OfficeInspectionLimit.Exceeded("encryption", "MaximumDecryptedPackageBytes",
                    maximumDecryptedPackageBytes.Value);
            }
            if (packageSize > int.MaxValue) {
                throw new NotSupportedException("Encrypted packages larger than 2 GB are not supported by this API.");
            }

            int plainLength = (int)packageSize;
            int encryptedLength = RoundUp(plainLength, BlockSize);
            if (8L + encryptedLength > encryptedPackage.Length) {
                throw new InvalidDataException("EncryptedPackage stream ended before all package data was read.");
            }

            var packageBytes = new byte[plainLength];
            using Aes aes = CreateAesEcb(key);
            using ICryptoTransform decryptor = aes.CreateDecryptor();
            // ECB blocks are independent, so the payload is decrypted in segment-sized chunks to observe cancellation.
            byte[] chunk = new byte[SegmentSize];
            try {
                for (int offset = 0; offset < encryptedLength; offset += SegmentSize) {
                    cancellationToken.ThrowIfCancellationRequested();
                    int count = Math.Min(SegmentSize, encryptedLength - offset);
                    int written = decryptor.TransformBlock(encryptedPackage, 8 + offset, count, chunk, 0);
                    if (written != count) {
                        throw new CryptographicException("The encrypted package could not be decrypted.");
                    }
                    Buffer.BlockCopy(chunk, 0, packageBytes, offset, Math.Min(count, plainLength - offset));
                }
            } finally {
                Clear(chunk);
            }
            return packageBytes;
        }

        private static byte[] DecryptAesEcb(byte[] data, int offset, int count, byte[] key) {
            using Aes aes = CreateAesEcb(key);
            using ICryptoTransform decryptor = aes.CreateDecryptor();
            return decryptor.TransformFinalBlock(data, offset, count);
        }

        private static Aes CreateAesEcb(byte[] key) {
            Aes aes = Aes.Create();
            aes.KeySize = key.Length * 8;
            aes.BlockSize = BlockSize * 8;
            aes.Mode = CipherMode.ECB;
            aes.Padding = PaddingMode.None;
            aes.Key = key;
            return aes;
        }

        private sealed class StandardDescriptor {
            private StandardDescriptor(int keyBits, byte[] salt, byte[] encryptedVerifier, byte[] encryptedVerifierHash) {
                KeyBits = keyBits;
                Salt = salt;
                EncryptedVerifier = encryptedVerifier;
                EncryptedVerifierHash = encryptedVerifierHash;
            }

            internal int KeyBits { get; }
            internal byte[] Salt { get; }
            internal byte[] EncryptedVerifier { get; }
            internal byte[] EncryptedVerifierHash { get; }

            // EncryptionInfo: version (4), flags (4), header size (4), EncryptionHeader, EncryptionVerifier.
            internal static StandardDescriptor Parse(byte[] info) {
                if (info.Length < 12) {
                    throw new InvalidDataException("EncryptionInfo stream is too small.");
                }

                uint flags = ReadUInt32(info, 4);
                RequireAesCryptoApi(flags);
                uint headerSize = ReadUInt32(info, 8);
                // The fixed header fields take 32 bytes; the CSP name that follows is not used.
                if (headerSize < 32 || headerSize > info.Length - 12L) {
                    throw new InvalidDataException("EncryptionInfo header size is outside the stream.");
                }

                const int header = 12;
                RequireAesCryptoApi(ReadUInt32(info, header));
                if (ReadUInt32(info, header + 4) != 0) {
                    throw new InvalidDataException("EncryptionInfo header extra size must be zero.");
                }
                int keyBits = ReadKeyBits(ReadUInt32(info, header + 8), ReadUInt32(info, header + 16));
                uint hashAlgorithm = ReadUInt32(info, header + 12);
                if (hashAlgorithm != 0 && hashAlgorithm != 0x8004) {
                    throw new NotSupportedException("Only SHA-1 Standard encryption is supported.");
                }

                int verifier = header + (int)headerSize;
                const int verifierLength = 4 + StandardSaltSize + 16 + 4 + StandardEncryptedVerifierHashSize;
                if (info.Length - verifier < verifierLength) {
                    throw new InvalidDataException("EncryptionInfo verifier is incomplete.");
                }
                if (ReadUInt32(info, verifier) != StandardSaltSize) {
                    throw new InvalidDataException("EncryptionInfo salt size must be 16.");
                }
                if (ReadUInt32(info, verifier + 4 + StandardSaltSize + 16) != StandardVerifierHashSize) {
                    throw new InvalidDataException("EncryptionInfo verifier hash size must be 20.");
                }

                return new StandardDescriptor(keyBits,
                    Slice(info, verifier + 4, StandardSaltSize),
                    Slice(info, verifier + 4 + StandardSaltSize, 16),
                    Slice(info, verifier + 4 + StandardSaltSize + 16 + 4, StandardEncryptedVerifierHashSize));
            }

            // Standard encryption needs the CryptoAPI and AES flags and no external key provider.
            private static void RequireAesCryptoApi(uint flags) {
                if ((flags & StandardCryptoApiFlag) == 0 || (flags & StandardAesFlag) == 0 || (flags & StandardExternalFlag) != 0) {
                    throw new NotSupportedException("Only AES Standard encryption with a password is supported.");
                }
            }

            private static int ReadKeyBits(uint algorithm, uint keySize) {
                int keyBits = algorithm switch {
                    0x660E => 128,
                    0x660F => 192,
                    0x6610 => 256,
                    // With the AES flag set, an unspecified algorithm is AES-128.
                    0 => keySize == 0 ? 128 : (int)Math.Min(keySize, int.MaxValue),
                    _ => throw new NotSupportedException("Only AES Standard encryption is supported.")
                };
                if (keyBits != 128 && keyBits != 192 && keyBits != 256) {
                    throw new InvalidDataException("EncryptionInfo key size is not an AES key size.");
                }
                if (keySize != 0 && keySize != keyBits) {
                    throw new InvalidDataException("EncryptionInfo key size does not match its algorithm.");
                }
                return keyBits;
            }

            private static byte[] Slice(byte[] source, int offset, int count) {
                byte[] result = new byte[count];
                Buffer.BlockCopy(source, offset, result, 0, count);
                return result;
            }
        }
    }
}
