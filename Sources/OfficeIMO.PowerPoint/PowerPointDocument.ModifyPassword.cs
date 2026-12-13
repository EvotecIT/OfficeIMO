using System.Security.Cryptography;
using System.Text;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.OpenXml;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.PowerPoint {
    public sealed partial class PowerPointDocument {
        private const int ModifyPasswordSpinCount = 100000;
        // A document could ask for billions of iterations; PowerPoint writes 100,000.
        private const int MaximumModifyPasswordSpinCount = 10000000;

        /// <summary>
        /// Whether the presentation asks for a password to modify it (File &gt; Info &gt; Protect Presentation). PowerPoint
        /// still opens it read-only without the password; this isn't encryption.
        /// </summary>
        public bool HasModifyPassword {
            get {
                ThrowIfDisposed();
                return PresentationPartRef.Root.Child(OfficeXmlNamespaces.PresentationML, "modifyVerifier").Exists;
            }
        }

        /// <summary>Sets the password to modify the presentation, or removes it when <paramref name="password"/> is null.</summary>
        /// <remarks>The password is stored as a salted SHA-512 hash, as PowerPoint 2013 and later write it.</remarks>
        [PowerForge.Fluent.FluentMutator]
        internal void SetModifyPassword(string? password) {
            ThrowIfDisposed();
            if (password != null && password.Length == 0) throw new ArgumentException("The password can't be empty; pass null to remove it.", nameof(password));
            RequireEditablePackage();
            PowerPointPartRef part = PresentationPartRef;
            OfficeXmlNode root = part.Root;
            root.RemoveChildren(OfficeXmlNamespaces.PresentationML, "modifyVerifier");
            if (password != null) {
                byte[] salt = new byte[16];
                using (var random = RandomNumberGenerator.Create()) random.GetBytes(salt);
                OfficeXmlNode verifier = root.CreateElement(OfficeXmlNamespaces.PresentationML, "modifyVerifier");
                verifier.SetAttribute("algorithmName", "SHA-512");
                verifier.SetAttribute("hashValue", System.Convert.ToBase64String(HashModifyPassword(password, salt, ModifyPasswordSpinCount)));
                verifier.SetAttribute("saltValue", System.Convert.ToBase64String(salt));
                verifier.SetInt32Attribute("spinValue", ModifyPasswordSpinCount);
                root.InsertOrdered(verifier, PPresentationView.Order);
            }
            part.MarkEdited();
        }

        /// <summary>Whether <paramref name="password"/> is the presentation's password to modify.</summary>
        /// <remarks>Reads both forms PowerPoint writes: the ISO form (<c>algorithmName</c>, <c>hashValue</c>, <c>saltValue</c>)
        /// and the legacy one (<c>cryptAlgorithmSid</c>, <c>hashData</c>, <c>saltData</c>), hashed the same way.</remarks>
        /// <exception cref="NotSupportedException">The password is stored with a hash other than MD5, SHA-1, SHA-256, SHA-384 or SHA-512,
        /// or asks for more than 10,000,000 hash iterations.</exception>
        public bool VerifyModifyPassword(string password) {
            ArgumentNullException.ThrowIfNull(password);
            ThrowIfDisposed();
            OfficeXmlNode verifier = PresentationPartRef.Root.Child(OfficeXmlNamespaces.PresentationML, "modifyVerifier");
            if (verifier.IsNone) return false;
            string? hash = verifier.Attribute("hashValue"), salt = verifier.Attribute("saltValue");
            string algorithm = verifier.Attribute("algorithmName") ?? "SHA-512";
            int spinCount = verifier.Int32Attribute("spinValue") ?? 0;
            if (hash == null || salt == null) {
                hash = verifier.Attribute("hashData");
                salt = verifier.Attribute("saltData");
                if (hash == null || salt == null) throw new NotSupportedException("The password to modify has no hash to compare with.");
                algorithm = verifier.Attribute("cryptAlgorithmSid") switch {
                    "1" => "MD2",
                    "2" => "MD4",
                    "3" => "MD5",
                    "4" or null => "SHA-1",
                    "12" => "SHA-256",
                    "13" => "SHA-384",
                    "14" => "SHA-512",
                    string sid => "algorithm id " + sid
                };
                spinCount = verifier.Int32Attribute("spinCount") ?? 0;
            }
            if (spinCount < 0 || spinCount > MaximumModifyPasswordSpinCount) {
                throw new NotSupportedException("The password to modify asks for " + spinCount + " hash iterations, more than the "
                    + MaximumModifyPasswordSpinCount + " this reader runs.");
            }
            byte[] expected = OfficeBase64.FromBase64String(hash);
            byte[] actual = HashModifyPassword(password, OfficeBase64.FromBase64String(salt), spinCount, algorithm);
            return expected.Length == actual.Length && expected.Zip(actual, (left, right) => left == right).All(same => same);
        }

        // ISO/IEC 29500 password hash: the hash of salt and UTF-16 password, then rehashed with a little-endian counter.
        private static byte[] HashModifyPassword(string password, byte[] salt, int spinCount, string algorithm = "SHA-512") {
            using HashAlgorithm hasher = algorithm.ToUpperInvariant() switch {
                "SHA-512" => SHA512.Create(),
                "SHA-384" => SHA384.Create(),
                "SHA-256" => SHA256.Create(),
                "SHA-1" => SHA1.Create(),
                "MD5" => MD5.Create(),
                _ => throw new NotSupportedException("The password to modify uses the unsupported hash " + algorithm + ".")
            };
            // The verifier hashes at most 255 characters, without a leading byte order mark.
            if (password.Length > 0 && password[0] == '\uFEFF') password = password.Substring(1);
            if (password.Length > 255) password = password.Substring(0, 255);
            byte[] passwordBytes = Encoding.Unicode.GetBytes(password);
            byte[] hash = hasher.ComputeHash(salt.Concat(passwordBytes).ToArray());
            byte[] buffer = new byte[hash.Length + 4];
            for (int iteration = 0; iteration < spinCount; iteration++) {
                Buffer.BlockCopy(hash, 0, buffer, 0, hash.Length);
                buffer[hash.Length] = (byte)iteration;
                buffer[hash.Length + 1] = (byte)(iteration >> 8);
                buffer[hash.Length + 2] = (byte)(iteration >> 16);
                buffer[hash.Length + 3] = (byte)(iteration >> 24);
                hash = hasher.ComputeHash(buffer);
            }
            return hash;
        }
    }
}
