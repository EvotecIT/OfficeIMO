using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;
using OfficeIMO.Provenance;

namespace OfficeIMO.Security;

/// <summary>Creates the COSE signature of a claim (RFC 9052) with a key that never leaves its provider.</summary>
internal sealed class C2paClaimSigner {
    // The size has to be known before the timestamp exists. Tokens with a certificate chain usually take 4 to 7 KB.
    private const int MaximumTimestampBytes = 16 * 1024;
    private const int Reserve = 300;
    private readonly AsymmetricAlgorithm _key;
    private readonly HashAlgorithmName _digest;
    private readonly Rfc3161TimestampClient? _timestamps;
    private readonly byte[] _protected;
    private readonly int _signatureLength;
    private readonly CancellationToken _cancellationToken;

    internal C2paClaimSigner(AsymmetricAlgorithm key, IReadOnlyList<byte[]> certificates, Rfc3161TimestampClient? timestamps, CancellationToken cancellationToken) {
        _key = key;
        _timestamps = timestamps;
        _cancellationToken = cancellationToken;
        long algorithm;
        switch (key) {
            case RSA rsa:
                (algorithm, _digest, _signatureLength) = (-37L, HashAlgorithmName.SHA256, (rsa.KeySize + 7) / 8);
                break;
            case ECDsa ec:
                (algorithm, _digest) = ec.KeySize switch {
                    256 => (-7L, HashAlgorithmName.SHA256),
                    384 => (-35L, HashAlgorithmName.SHA384),
                    521 => (-36L, HashAlgorithmName.SHA512),
                    _ => throw new NotSupportedException("Content Credentials need an elliptic curve key on P-256, P-384 or P-521.")
                };
                _signatureLength = (ec.KeySize + 7) / 8 * 2;
                break;
            default:
                throw new NotSupportedException("Content Credentials need an RSA or ECDSA key.");
        }
        _protected = C2paCborWriter.Encode(C2paCborWriter.Map((1L, algorithm),
            (33L, certificates.Count == 1 ? certificates[0] : certificates.Cast<object>().ToArray())));
        Length = Encode(new byte[_signatureLength], timestamps == null ? null : new byte[MaximumTimestampBytes], Reserve).Length;
    }

    /// <summary>Length of every signature this signer creates.</summary>
    internal int Length { get; }

    internal byte[] Sign(byte[] claim) {
        byte[] signed = C2paCborWriter.Encode(new object[] { "Signature1", _protected, Array.Empty<byte>(), claim });
        byte[] hash;
        using (IncrementalHash digest = IncrementalHash.CreateHash(_digest)) {
            digest.AppendData(signed);
            hash = digest.GetHashAndReset();
        }
        byte[] signature = _key is RSA rsa ? rsa.SignHash(hash, _digest, RSASignaturePadding.Pss) : ((ECDsa)_key).SignHash(hash);
        if (signature.Length != _signatureLength) throw new CryptographicException("The key returned a signature of an unexpected length.");
        byte[]? timestamp = null;
        if (_timestamps != null) {
            byte[] stamped = C2paCborWriter.Encode(new object[] { "CounterSignature", _protected, Array.Empty<byte>(), C2paCborWriter.Encode(signature) });
            // On the thread pool, so that a transport cannot wait for the context this thread blocks.
            Task<byte[]> request = Task.Run(() => _timestamps.GetTimestampAsync(stamped, _cancellationToken), _cancellationToken);
            Task.WaitAny(new Task[] { request }, _cancellationToken);
            timestamp = request.GetAwaiter().GetResult();
            if (timestamp.Length > MaximumTimestampBytes) throw new CryptographicException("The timestamp is larger than a credential can hold here.");
        }
        int missing = Length - Encode(signature, timestamp, Reserve).Length;
        return Encode(signature, timestamp, Reserve + missing);
    }

    private byte[] Encode(byte[] signature, byte[]? timestamp, int padding) {
        // The length field in front of the token gets shorter with it, never by more than the padding makes up for.
        object? stamps = timestamp == null ? null
            : C2paCborWriter.Map(("tstTokens", new object[] { C2paCborWriter.Map(("val", timestamp)) }));
        byte[] unprotected = C2paCborWriter.Encode(C2paCborWriter.Map(("sigTst2", stamps), ("pad", new byte[padding])));
        // Tag 18 with four items, the third one null because the claim is in a box of its own.
        return C2paManifestWriter.Join(new byte[] { 0xD2, 0x84 }, C2paCborWriter.Encode(_protected), unprotected, new byte[] { 0xF6 }, C2paCborWriter.Encode(signature));
    }

    /// <summary>The leaf and its issuers, as far as they are supplied. A root certificate does not belong into the credential.</summary>
    internal static List<byte[]> CreateChain(X509Certificate2 certificate, IEnumerable<X509Certificate2> additional) {
        var chain = new List<byte[]> { certificate.RawData };
        foreach (X509Certificate2 item in additional) {
            if (IsRoot(item) || chain.Any(known => known.SequenceEqual(item.RawData))) continue;
            chain.Add(item.RawData);
        }
        return chain;
    }

    /// <summary>Equal names are not enough: an authority that changes its key can issue a certificate to itself, signed with the old key.</summary>
    private static bool IsRoot(X509Certificate2 certificate) {
        if (!certificate.SubjectName.RawData.SequenceEqual(certificate.IssuerName.RawData)) return false;
        Org.BouncyCastle.X509.X509Certificate parsed = C2paTrust.Parse(certificate.RawData);
        try {
            parsed.Verify(parsed.GetPublicKey());
            return true;
        } catch (Exception exception) when (exception is not OutOfMemoryException) {
            return false;
        }
    }
}
