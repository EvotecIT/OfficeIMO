using System.Globalization;
using System.Text;
using System.Xml.Linq;

namespace OfficeIMO.Core.Internal {
    internal static partial class OfficeEncryption {
        private sealed class AgileDescriptor {
            public byte[] KeyDataSaltValue = Array.Empty<byte>();
            public int KeyDataSaltSize;
            public int KeyDataKeyBits;
            public string KeyDataHashAlgorithm = "SHA512";
            public byte[] PasswordSaltValue = Array.Empty<byte>();
            public int PasswordKeyBits;
            public int PasswordHashSize;
            public string PasswordHashAlgorithm = "SHA512";
            public int SpinCount;
            public byte[] EncryptedVerifierHashInput = Array.Empty<byte>();
            public byte[] EncryptedVerifierHashValue = Array.Empty<byte>();
            public byte[] EncryptedKeyValue = Array.Empty<byte>();
            public byte[] EncryptedHmacKey = Array.Empty<byte>();
            public byte[] EncryptedHmacValue = Array.Empty<byte>();

            public static AgileDescriptor Parse(byte[] encryptionInfoBytes) {
                if (encryptionInfoBytes.Length < 8) {
                    throw new InvalidDataException("EncryptionInfo stream is too small.");
                }

                ushort major = ReadUInt16(encryptionInfoBytes, 0);
                ushort minor = ReadUInt16(encryptionInfoBytes, 2);
                if (major != 4 || minor != 4) {
                    throw new NotSupportedException("Only Office Agile and Standard encryption are supported.");
                }

                string xml = Encoding.UTF8.GetString(encryptionInfoBytes, 8, encryptionInfoBytes.Length - 8).TrimEnd('\0', ' ', '\r', '\n', '\t');
                var document = XDocument.Parse(xml);
                XNamespace ns = EncryptionNamespace;
                XNamespace p = PasswordNamespace;

                var keyData = document.Root?.Element(ns + "keyData") ?? throw new InvalidDataException("EncryptionInfo is missing keyData.");
                var dataIntegrity = document.Root.Element(ns + "dataIntegrity") ?? throw new InvalidDataException("EncryptionInfo is missing dataIntegrity.");
                var encryptedKey = document.Root
                    .Element(ns + "keyEncryptors")?
                    .Elements(ns + "keyEncryptor")
                    .Select(e => e.Element(p + "encryptedKey"))
                    .FirstOrDefault(e => e != null) ?? throw new InvalidDataException("EncryptionInfo is missing password encryptedKey.");

                return new AgileDescriptor {
                    KeyDataSaltSize = ReadRequiredInt(keyData, "saltSize"),
                    KeyDataKeyBits = ReadRequiredInt(keyData, "keyBits"),
                    KeyDataHashAlgorithm = ReadRequiredString(keyData, "hashAlgorithm"),
                    KeyDataSaltValue = ReadSalt(keyData),
                    EncryptedHmacKey = OfficeBase64.FromBase64String(ReadRequiredString(dataIntegrity, "encryptedHmacKey")),
                    EncryptedHmacValue = OfficeBase64.FromBase64String(ReadRequiredString(dataIntegrity, "encryptedHmacValue")),
                    SpinCount = ReadSpinCount(encryptedKey),
                    PasswordKeyBits = ReadRequiredInt(encryptedKey, "keyBits"),
                    PasswordHashSize = ReadRequiredInt(encryptedKey, "hashSize"),
                    PasswordHashAlgorithm = ReadRequiredString(encryptedKey, "hashAlgorithm"),
                    PasswordSaltValue = ReadSalt(encryptedKey),
                    EncryptedVerifierHashInput = OfficeBase64.FromBase64String(ReadRequiredString(encryptedKey, "encryptedVerifierHashInput")),
                    EncryptedVerifierHashValue = OfficeBase64.FromBase64String(ReadRequiredString(encryptedKey, "encryptedVerifierHashValue")),
                    EncryptedKeyValue = OfficeBase64.FromBase64String(ReadRequiredString(encryptedKey, "encryptedKeyValue"))
                };
            }

            private static string ReadRequiredString(XElement element, string name) {
                return element.Attribute(name)?.Value ?? throw new InvalidDataException($"EncryptionInfo is missing '{name}'.");
            }

            private static int ReadRequiredInt(XElement element, string name) {
                return int.Parse(ReadRequiredString(element, name), CultureInfo.InvariantCulture);
            }

            // [MS-OFFCRYPTO] 2.3.4.10 allows 0 to 10,000,000 rounds.
            private static int ReadSpinCount(XElement element) {
                string text = ReadRequiredString(element, "spinCount");
                if (!int.TryParse(text, NumberStyles.Integer, CultureInfo.InvariantCulture, out int count) || count < 0 || count > MaximumSpinCount) {
                    throw new InvalidDataException($"EncryptionInfo spinCount '{text}' is outside the range of 0 to {MaximumSpinCount} that Office files allow.");
                }
                return count;
            }

            private static byte[] ReadSalt(XElement element) {
                int size = ReadRequiredInt(element, "saltSize");
                if (size < 1 || size > 65536) {
                    throw new InvalidDataException("EncryptionInfo saltSize is outside the supported range.");
                }

                byte[] salt = OfficeBase64.FromBase64String(ReadRequiredString(element, "saltValue"));
                if (salt.Length != size) {
                    throw new InvalidDataException("EncryptionInfo saltValue length does not match saltSize.");
                }

                return salt;
            }
        }
    }
}
