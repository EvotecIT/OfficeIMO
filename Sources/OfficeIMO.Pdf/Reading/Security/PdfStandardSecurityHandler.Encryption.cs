using System.Security.Cryptography;

namespace OfficeIMO.Pdf;

internal sealed partial class PdfStandardSecurityHandler {
    /// <summary>
    /// False when strings are encrypted but ordinary streams are not. Object streams would then expose the strings
    /// packed into them.
    /// </summary>
    internal bool ProtectsObjectStreams => _streamMethod != PdfCryptMethod.Identity || _stringMethod == PdfCryptMethod.Identity;

    internal PdfObject EncryptObject(int objectNumber, int generation, PdfObject value, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        if (value is PdfStringObj text) {
            return new PdfStringObj(EncryptData(objectNumber, generation, text.RawBytes, _stringMethod), text.UseTextStringEncoding) {
                HasIncompleteSyntax = text.HasIncompleteSyntax
            };
        }

        if (value is PdfArray array) {
            var encrypted = new PdfArray { HasIncompleteSyntax = array.HasIncompleteSyntax };
            for (int i = 0; i < array.Items.Count; i++) {
                encrypted.Items.Add(EncryptObject(objectNumber, generation, array.Items[i], cancellationToken));
            }

            return encrypted;
        }

        if (value is PdfDictionary dictionary) {
            return EncryptDictionary(objectNumber, generation, dictionary, cancellationToken);
        }

        if (value is PdfStream stream) {
            PdfCryptMethod method = ResolveOutputStreamMethod(stream.Dictionary);
            PdfDictionary encryptedDictionary = EncryptDictionary(objectNumber, generation, stream.Dictionary, cancellationToken);
            cancellationToken.ThrowIfCancellationRequested();
            byte[] encryptedData = method == PdfCryptMethod.Identity
                ? stream.Data
                : EncryptData(objectNumber, generation, stream.Data, method);
            return new PdfStream(encryptedDictionary, encryptedData, stream.DecodingFailed, stream.DecodingError) {
                HasIncompleteSyntax = stream.HasIncompleteSyntax
            };
        }

        return value;
    }

    private PdfDictionary EncryptDictionary(int objectNumber, int generation, PdfDictionary dictionary, CancellationToken cancellationToken) {
        var encrypted = new PdfDictionary { HasIncompleteSyntax = dictionary.HasIncompleteSyntax };
        foreach (KeyValuePair<string, PdfObject> item in dictionary.Items) {
            cancellationToken.ThrowIfCancellationRequested();
            encrypted.Items[item.Key] = IsSignatureContents(dictionary, item.Key)
                ? item.Value
                : EncryptObject(objectNumber, generation, item.Value, cancellationToken);
        }

        return encrypted;
    }

    private byte[] EncryptData(int objectNumber, int generation, byte[] data, PdfCryptMethod method) {
        if (method == PdfCryptMethod.Identity) {
            return data;
        }

        if (method == PdfCryptMethod.AesV3) {
            return EncryptAesCbc(_fileKey, data);
        }

        if (method == PdfCryptMethod.AesV4) {
            throw new PdfUnsupportedEncryptionException("OfficeIMO.Pdf does not write AES-GCM (/AESV4) content, so revision 7 files cannot receive incremental updates.");
        }

        byte[] objectKey = ComputeObjectKey(objectNumber, generation, method == PdfCryptMethod.AesV2);
        if (method == PdfCryptMethod.Rc4) {
            return Rc4.Transform(objectKey, data);
        }

        if (method == PdfCryptMethod.AesV2) {
            return EncryptAesCbc(objectKey, data);
        }

        throw new PdfUnsupportedEncryptionException("Unsupported PDF crypt filter method.");
    }

    private byte[] EncryptAesCbc(byte[] key, byte[] data) {
        var iv = new byte[16];
        using (RandomNumberGenerator random = RandomNumberGenerator.Create()) {
            random.GetBytes(iv);
        }

        byte[] ciphertext = PdfAesCryptography.EncryptPkcs7(key, iv, data, _aesCryptographyProvider);
        var result = new byte[iv.Length + ciphertext.Length];
        Buffer.BlockCopy(iv, 0, result, 0, iv.Length);
        Buffer.BlockCopy(ciphertext, 0, result, iv.Length, ciphertext.Length);
        return result;
    }
}
