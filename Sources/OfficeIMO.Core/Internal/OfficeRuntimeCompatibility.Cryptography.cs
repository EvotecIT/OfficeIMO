using System.Net.Http;
using System.Security.Cryptography;

namespace OfficeIMO.Internal {
    internal static partial class OfficeRuntimeCompatibility {
        /// <summary>Clears sensitive bytes; on modern runtimes the clear cannot be optimized away.</summary>
        internal static void ZeroMemory(byte[] buffer) {
#if NET8_0_OR_GREATER
            CryptographicOperations.ZeroMemory(buffer);
#else
            Array.Clear(buffer, 0, buffer.Length);
#endif
        }

        /// <summary>Returns cryptographically strong random bytes.</summary>
        internal static byte[] RandomBytes(int count) {
#if NET8_0_OR_GREATER
            return RandomNumberGenerator.GetBytes(count);
#else
            byte[] bytes = new byte[count];
            using (var generator = RandomNumberGenerator.Create()) generator.GetBytes(bytes);
            return bytes;
#endif
        }

        /// <summary>Encrypts with AES-CBC and PKCS #7 padding.</summary>
        internal static byte[] EncryptAesCbc(Aes aes, byte[] input, byte[] iv) {
#if NET8_0_OR_GREATER
            return aes.EncryptCbc(input, iv, PaddingMode.PKCS7);
#else
            aes.Mode = CipherMode.CBC; aes.Padding = PaddingMode.PKCS7; aes.IV = iv;
            using (ICryptoTransform encryptor = aes.CreateEncryptor()) return encryptor.TransformFinalBlock(input, 0, input.Length);
#endif
        }

        /// <summary>Decrypts AES-CBC with PKCS #7 padding.</summary>
        internal static byte[] DecryptAesCbc(Aes aes, byte[] input, byte[] iv) {
#if NET8_0_OR_GREATER
            return aes.DecryptCbc(input, iv, PaddingMode.PKCS7);
#else
            aes.Mode = CipherMode.CBC; aes.Padding = PaddingMode.PKCS7; aes.IV = iv;
            using (ICryptoTransform decryptor = aes.CreateDecryptor()) return decryptor.TransformFinalBlock(input, 0, input.Length);
#endif
        }

        /// <summary>Exports an RSA public key as DER SubjectPublicKeyInfo (rsaEncryption with NULL parameters).</summary>
        internal static byte[] ExportRsaSubjectPublicKeyInfo(RSA rsa) {
#if NET8_0_OR_GREATER
            return rsa.ExportSubjectPublicKeyInfo();
#else
            RSAParameters key = rsa.ExportParameters(false);
            byte[] publicKey = DerElement(0x30, DerInteger(key.Modulus!), DerInteger(key.Exponent!));
            byte[] algorithm = DerElement(0x30, new byte[] { 0x06, 0x09, 0x2A, 0x86, 0x48, 0x86, 0xF7, 0x0D, 0x01, 0x01, 0x01 }, new byte[] { 0x05, 0x00 });
            return DerElement(0x30, algorithm, DerElement(0x03, new byte[] { 0x00 }, publicKey));
#endif
        }

        /// <summary>Reads response content as a stream, observing cancellation where the framework supports it.</summary>
        internal static async Task<Stream> ReadAsStreamAsync(HttpContent content, CancellationToken token) {
#if NET8_0_OR_GREATER
            return await content.ReadAsStreamAsync(token).ConfigureAwait(false);
#else
            token.ThrowIfCancellationRequested();
            return await content.ReadAsStreamAsync().ConfigureAwait(false);
#endif
        }

        /// <summary>Reads response content as bytes, observing cancellation where the framework supports it.</summary>
        internal static async Task<byte[]> ReadAsByteArrayAsync(HttpContent content, CancellationToken token) {
#if NET8_0_OR_GREATER
            return await content.ReadAsByteArrayAsync(token).ConfigureAwait(false);
#else
            token.ThrowIfCancellationRequested();
            return await content.ReadAsByteArrayAsync().ConfigureAwait(false);
#endif
        }

#if !NET8_0_OR_GREATER
        private static byte[] DerInteger(byte[] unsignedBigEndian) {
            int start = 0;
            while (start < unsignedBigEndian.Length - 1 && unsignedBigEndian[start] == 0) start++;
            bool pad = (unsignedBigEndian[start] & 0x80) != 0;
            byte[] value = new byte[unsignedBigEndian.Length - start + (pad ? 1 : 0)];
            Buffer.BlockCopy(unsignedBigEndian, start, value, pad ? 1 : 0, unsignedBigEndian.Length - start);
            return DerElement(0x02, value);
        }

        private static byte[] DerElement(byte tag, params byte[][] parts) {
            int length = 0;
            foreach (byte[] part in parts) length = checked(length + part.Length);
            var output = new MemoryStream(length + 6);
            output.WriteByte(tag);
            if (length < 0x80) {
                output.WriteByte((byte)length);
            } else {
                int bytes = length > 0xFFFFFF ? 4 : length > 0xFFFF ? 3 : length > 0xFF ? 2 : 1;
                output.WriteByte((byte)(0x80 | bytes));
                for (int shift = (bytes - 1) * 8; shift >= 0; shift -= 8) output.WriteByte((byte)(length >> shift));
            }
            foreach (byte[] part in parts) output.Write(part, 0, part.Length);
            return output.ToArray();
        }
#endif
    }
}
