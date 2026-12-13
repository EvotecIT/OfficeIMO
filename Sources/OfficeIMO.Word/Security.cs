using System.Globalization;
using System.Security.Cryptography;
using System.Text;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Word.OpenXml;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Word {
    /// <summary>
    /// Based on http://blogs.msdn.com/b/vsod/archive/2010/04/05/how-to-set-the-editing-restrictions-in-word-using-open-xml-sdk-2-0.aspx
    /// Based on https://web.archive.org/web/20190108115756/https://blogs.msdn.microsoft.com/vsod/2010/04/05/how-to-set-the-editing-restrictions-in-word-using-open-xml-sdk-2-0/
    /// Based on https://gist.github.com/wullemsb/3230b00ca72cf98b33de/
    /// </summary>
    internal static class Security {
        private static readonly int[] InitialCodeArray = { 0xE1F0, 0x1D0F, 0xCC9C, 0x84C0, 0x110C, 0x0E10, 0xF1CE, 0x313E, 0x1872, 0xE139, 0xD40F, 0x84F9, 0x280C, 0xA96A, 0x4EC3 };

        private static readonly int[,] EncryptionMatrix = new int[15, 7] {
            /* char 1  */ {0xAEFC, 0x4DD9, 0x9BB2, 0x2745, 0x4E8A, 0x9D14, 0x2A09},
            /* char 2  */ {0x7B61, 0xF6C2, 0xFDA5, 0xEB6B, 0xC6F7, 0x9DCF, 0x2BBF},
            /* char 3  */ {0x4563, 0x8AC6, 0x05AD, 0x0B5A, 0x16B4, 0x2D68, 0x5AD0},
            /* char 4  */ {0x0375, 0x06EA, 0x0DD4, 0x1BA8, 0x3750, 0x6EA0, 0xDD40},
            /* char 5  */ {0xD849, 0xA0B3, 0x5147, 0xA28E, 0x553D, 0xAA7A, 0x44D5},
            /* char 6  */ {0x6F45, 0xDE8A, 0xAD35, 0x4A4B, 0x9496, 0x390D, 0x721A},
            /* char 7  */ {0xEB23, 0xC667, 0x9CEF, 0x29FF, 0x53FE, 0xA7FC, 0x5FD9},
            /* char 8  */ {0x47D3, 0x8FA6, 0x0F6D, 0x1EDA, 0x3DB4, 0x7B68, 0xF6D0},
            /* char 9  */ {0xB861, 0x60E3, 0xC1C6, 0x93AD, 0x377B, 0x6EF6, 0xDDEC},
            /* char 10 */ {0x45A0, 0x8B40, 0x06A1, 0x0D42, 0x1A84, 0x3508, 0x6A10},
            /* char 11 */ {0xAA51, 0x4483, 0x8906, 0x022D, 0x045A, 0x08B4, 0x1168},
            /* char 12 */ {0x76B4, 0xED68, 0xCAF1, 0x85C3, 0x1BA7, 0x374E, 0x6E9C},
            /* char 13 */ {0x3730, 0x6E60, 0xDCC0, 0xA9A1, 0x4363, 0x86C6, 0x1DAD},
            /* char 14 */ {0x3331, 0x6662, 0xCCC4, 0x89A9, 0x0373, 0x06E6, 0x0DCC},
            /* char 15 */ {0x1021, 0x2042, 0x4084, 0x8108, 0x1231, 0x2462, 0x48C4}
        };

        private const int W = OfficeXmlNamespaces.WordprocessingML;
        private const int MaxPasswordLength = 15;
        internal const int DefaultSpinCount = 100000;

        private static readonly string[] PasswordAttributes = {
            "algorithmName", "hashValue", "saltValue", "spinCount",
            "cryptProviderType", "cryptAlgorithmClass", "cryptAlgorithmType", "cryptAlgorithmSid", "cryptSpinCount",
            "cryptProvider", "algIdExt", "algIdExtSource", "cryptProviderTypeExt", "cryptProviderTypeExtSource", "hash", "salt"
        };

        /// <summary>
        /// Writes a SHA-512 password hash with a new random salt and replaces any earlier hash. It uses the
        /// <c>cryptAlgorithmSid</c>, <c>hash</c> and <c>salt</c> form that Word itself writes, hashed from Word's legacy key.
        /// </summary>
        internal static void SetPassword(OfficeXmlNode protection, string password) {
            byte[] salt = new byte[16];
            using (var random = RandomNumberGenerator.Create()) random.GetBytes(salt);
            byte[] hash = ComputeHash(LegacyKeyInput(password), salt, HashAlgorithmName.SHA512, DefaultSpinCount);
            ClearPassword(protection);
            protection.SetAttribute(W, "cryptProviderType", "rsaAES");
            protection.SetAttribute(W, "cryptAlgorithmClass", "hash");
            protection.SetAttribute(W, "cryptAlgorithmType", "typeAny");
            protection.SetAttribute(W, "cryptAlgorithmSid", "14");
            protection.SetAttribute(W, "cryptSpinCount", DefaultSpinCount.ToString(CultureInfo.InvariantCulture));
            protection.SetAttribute(W, "hash", Convert.ToBase64String(hash));
            protection.SetAttribute(W, "salt", Convert.ToBase64String(salt));
        }

        /// <summary>Removes every password attribute, modern and legacy.</summary>
        internal static void ClearPassword(OfficeXmlNode protection) {
            foreach (string name in PasswordAttributes) protection.RemoveAttribute(W, name);
        }

        internal static bool HasPassword(OfficeXmlNode protection) =>
            protection.Exists && (!string.IsNullOrEmpty(protection.WAttr("hashValue")) || !string.IsNullOrEmpty(protection.WAttr("hash")));

        /// <summary>
        /// Checks a password against the stored hash. Both the ISO attributes (<c>algorithmName</c>, <c>hashValue</c>,
        /// <c>saltValue</c>, <c>spinCount</c>) and the older <c>cryptAlgorithmSid</c>, <c>hash</c> and <c>salt</c> form are read.
        /// </summary>
        internal static bool Verify(OfficeXmlNode protection, string password) {
            if (!HasPassword(protection)) return true;
            bool modern = !string.IsNullOrEmpty(protection.WAttr("hashValue"));
            string? hashText = modern ? protection.WAttr("hashValue") : protection.WAttr("hash");
            string? saltText = modern ? protection.WAttr("saltValue") : protection.WAttr("salt");
            string? spinText = modern ? protection.WAttr("spinCount") : protection.WAttr("cryptSpinCount");
            HashAlgorithmName algorithm = modern
                ? FromAlgorithmName(protection.WAttr("algorithmName"))
                : FromAlgorithmSid(protection.WAttr("cryptAlgorithmSid"));
            byte[] expected, salt;
            try {
                expected = OfficeBase64.FromBase64String(hashText ?? string.Empty);
                salt = OfficeBase64.FromBase64String(saltText ?? string.Empty);
            } catch (FormatException) {
                return false;
            }
            int spinCount = int.TryParse(spinText, NumberStyles.Integer, CultureInfo.InvariantCulture, out int spin) && spin >= 0 ? spin : 0;
            // The ISO attributes hash the password itself; the older attributes hash Word's legacy key.
            byte[] input = modern ? Encoding.Unicode.GetBytes(password ?? string.Empty) : LegacyKeyInput(password ?? string.Empty);
            byte[] actual = ComputeHash(input, salt, algorithm, spinCount);
            if (actual.Length != expected.Length) return false;
            int difference = 0;
            for (int index = 0; index < actual.Length; index++) difference |= actual[index] ^ expected[index];
            return difference == 0;
        }

        private static HashAlgorithmName FromAlgorithmName(string? name) => name?.ToUpperInvariant() switch {
            "SHA-512" or "SHA512" => HashAlgorithmName.SHA512,
            "SHA-384" or "SHA384" => HashAlgorithmName.SHA384,
            "SHA-256" or "SHA256" => HashAlgorithmName.SHA256,
            "SHA-1" or "SHA1" => HashAlgorithmName.SHA1,
            "MD5" => HashAlgorithmName.MD5,
            _ => throw new NotSupportedException($"The protection password uses the unsupported hash algorithm '{name}'.")
        };

        private static HashAlgorithmName FromAlgorithmSid(string? sid) => sid switch {
            "3" => HashAlgorithmName.MD5,
            "4" or null or "" => HashAlgorithmName.SHA1,
            "12" => HashAlgorithmName.SHA256,
            "13" => HashAlgorithmName.SHA384,
            "14" => HashAlgorithmName.SHA512,
            _ => throw new NotSupportedException($"The protection password uses the unsupported hash algorithm identifier '{sid}'.")
        };

        private static HashAlgorithm CreateAlgorithm(HashAlgorithmName name) {
            if (name == HashAlgorithmName.SHA512) return SHA512.Create();
            if (name == HashAlgorithmName.SHA384) return SHA384.Create();
            if (name == HashAlgorithmName.SHA256) return SHA256.Create();
            if (name == HashAlgorithmName.MD5) return MD5.Create();
            return SHA1.Create();
        }

        /// <summary>
        /// Word's legacy hash input: the password reduced to the legacy 32-bit key, written as an upper-case hex string
        /// in UTF-16 (ECMA-376 Part 4, 14.8.1).
        /// </summary>
        private static byte[] LegacyKeyInput(string password) =>
            Encoding.Unicode.GetBytes(LegacyKey(password).ToString("X8", CultureInfo.InvariantCulture));

        /// <summary>
        /// Hashes the password input with the salt in front, then iterates with a little-endian iteration counter
        /// appended to each round (ECMA-376 Part 1, 17.15.1.29).
        /// </summary>
        internal static byte[] ComputeHash(byte[] key, byte[] salt, HashAlgorithmName algorithmName, int spinCount) {
            using HashAlgorithm algorithm = CreateAlgorithm(algorithmName);
            byte[] buffer = new byte[salt.Length + key.Length];
            Buffer.BlockCopy(salt, 0, buffer, 0, salt.Length);
            Buffer.BlockCopy(key, 0, buffer, salt.Length, key.Length);
            byte[] hash = algorithm.ComputeHash(buffer);
            byte[] round = new byte[hash.Length + 4];
            for (int iteration = 0; iteration < spinCount; iteration++) {
                Buffer.BlockCopy(hash, 0, round, 0, hash.Length);
                round[hash.Length] = (byte)iteration;
                round[hash.Length + 1] = (byte)(iteration >> 8);
                round[hash.Length + 2] = (byte)(iteration >> 16);
                round[hash.Length + 3] = (byte)(iteration >> 24);
                hash = algorithm.ComputeHash(round);
            }
            return hash;
        }

        /// <summary>
        /// Computes the legacy key with its bytes reversed, so its hex form matches what Word hashes. An empty password gives zero.
        /// </summary>
        private static uint LegacyKey(string password) {
            if (string.IsNullOrEmpty(password)) return 0;
            password = password.Substring(0, Math.Min(password.Length, MaxPasswordLength));
            // Each character contributes its low byte, or its high byte when the low byte is zero.
            byte[] characters = new byte[password.Length];
            for (int index = 0; index < password.Length; index++) {
                int value = password[index];
                characters[index] = (byte)(value & 0xFF);
                if (characters[index] == 0) characters[index] = (byte)((value >> 8) & 0xFF);
            }

            int high = InitialCodeArray[characters.Length - 1];
            for (int index = 0; index < characters.Length; index++) {
                int row = MaxPasswordLength - characters.Length + index;
                for (int bit = 0; bit < 7; bit++) {
                    if ((characters[index] & (1 << bit)) != 0) high ^= EncryptionMatrix[row, bit];
                }
            }

            int low = 0;
            for (int index = characters.Length - 1; index >= 0; index--) {
                low = (((low >> 14) & 0x0001) | ((low << 1) & 0x7FFF)) ^ characters[index];
            }
            low = (((low >> 14) & 0x0001) | ((low << 1) & 0x7FFF)) ^ characters.Length ^ 0xCE4B;

            uint combined = unchecked((uint)((high << 16) | low));
            return ((combined & 0xFF) << 24) | ((combined & 0xFF00) << 8) | ((combined >> 8) & 0xFF00) | (combined >> 24);
        }
    }
}
