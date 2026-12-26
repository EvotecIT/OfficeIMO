using Org.BouncyCastle.Asn1;
using Org.BouncyCastle.Asn1.X509;
using Org.BouncyCastle.Crypto;
using Org.BouncyCastle.Crypto.Digests;
using Org.BouncyCastle.Crypto.Engines;
using Org.BouncyCastle.Crypto.Generators;
using Org.BouncyCastle.Crypto.Operators;
using Org.BouncyCastle.Crypto.Parameters;
using Org.BouncyCastle.Crypto.Signers;
using Org.BouncyCastle.Math;
using Org.BouncyCastle.Ocsp;
using Org.BouncyCastle.Security;
using Org.BouncyCastle.Tsp;
using Org.BouncyCastle.Utilities.Collections;
using BcCertificate = Org.BouncyCastle.X509.X509Certificate;
using BcCertificateGenerator = Org.BouncyCastle.X509.X509V3CertificateGenerator;

namespace OfficeIMO.Tests;

/// <summary>A throwaway certificate authority that only exists in memory.</summary>
internal sealed class C2paTestAuthority {
    private const string ClaimSigning = "1.3.6.1.4.1.62558.2.1";
    private static readonly SecureRandom Random = new();
    private static readonly AsymmetricCipherKeyPair Rsa = Generate(new RsaKeyPairGenerator(), new RsaKeyGenerationParameters(BigInteger.ValueOf(65537), Random, 2048, 64));
    private readonly AsymmetricCipherKeyPair _keys = CreateKeys("ES256");
    private static long _serial = 1;

    internal C2paTestAuthority(string name) {
        Name = new X509Name("CN=" + name);
        Certificate = Issue(Name, _keys.Public, DateTime.UtcNow.AddYears(-20), DateTime.UtcNow.AddYears(20), null, true);
    }

    internal X509Name Name { get; }
    internal BcCertificate Certificate { get; }

    internal string WritePem(string directory) => WritePem(directory, Certificate);

    internal static string WritePem(string directory, params BcCertificate[] certificates) {
        string path = Path.Combine(directory, Guid.NewGuid().ToString("N") + ".pem");
        File.WriteAllText(path, string.Concat(certificates.Select(certificate =>
            "-----BEGIN CERTIFICATE-----\n" + Convert.ToBase64String(certificate.GetEncoded()) + "\n-----END CERTIFICATE-----\n")));
        return path;
    }

    internal static AsymmetricCipherKeyPair CreateKeys(string algorithm) => algorithm switch {
        "ES256" => CreateEcKeys("P-256"),
        "ES384" => CreateEcKeys("P-384"),
        "ES512" => CreateEcKeys("P-521"),
        "EdDSA" => Generate(new Ed25519KeyPairGenerator(), new Ed25519KeyGenerationParameters(Random)),
        _ => Rsa
    };

    private static AsymmetricCipherKeyPair CreateEcKeys(string curve) =>
        Generate(new ECKeyPairGenerator(), new ECKeyGenerationParameters(Org.BouncyCastle.Asn1.X9.ECNamedCurveTable.GetOid(curve), Random));

    private static AsymmetricCipherKeyPair Generate(IAsymmetricCipherKeyPairGenerator generator, KeyGenerationParameters parameters) {
        generator.Init(parameters);
        return generator.GenerateKeyPair();
    }

    internal C2paTestSigner CreateSigner(string algorithm = "ES256", DateTime? notBefore = null, DateTime? notAfter = null, string usage = ClaimSigning) {
        AsymmetricCipherKeyPair keys = CreateKeys(algorithm);
        BcCertificate certificate = Issue(new X509Name("CN=Test Signer,O=Test"), keys.Public,
            notBefore ?? DateTime.UtcNow.AddDays(-1), notAfter ?? DateTime.UtcNow.AddDays(30), usage, false);
        return new C2paTestSigner(algorithm, keys.Private, certificate);
    }

    private BcCertificate Issue(X509Name subject, AsymmetricKeyParameter key, DateTime notBefore, DateTime notAfter, string? usage, bool authority) {
        var generator = new BcCertificateGenerator();
        generator.SetSerialNumber(BigInteger.ValueOf(Interlocked.Increment(ref _serial)));
        generator.SetIssuerDN(Name);
        generator.SetSubjectDN(subject);
        generator.SetNotBefore(notBefore);
        generator.SetNotAfter(notAfter);
        generator.SetPublicKey(key);
        generator.AddExtension(X509Extensions.BasicConstraints, true, new BasicConstraints(authority));
        generator.AddExtension(X509Extensions.KeyUsage, true, new KeyUsage(authority ? KeyUsage.KeyCertSign | KeyUsage.CrlSign | KeyUsage.DigitalSignature : KeyUsage.DigitalSignature));
        generator.AddExtension(X509Extensions.AuthorityKeyIdentifier, false, Org.BouncyCastle.X509.Extension.X509ExtensionUtilities.CreateAuthorityKeyIdentifier(_keys.Public));
        generator.AddExtension(X509Extensions.SubjectKeyIdentifier, false, Org.BouncyCastle.X509.Extension.X509ExtensionUtilities.CreateSubjectKeyIdentifier(key));
        if (usage != null) generator.AddExtension(X509Extensions.ExtendedKeyUsage, true, ExtendedKeyUsage.GetInstance(new DerSequence(new DerObjectIdentifier(usage))));
        return generator.Generate(new Asn1SignatureFactory("SHA256withECDSA", _keys.Private));
    }

    /// <summary>Stamps data at a chosen time, the way an RFC 3161 timestamp authority does.</summary>
    internal byte[] Stamp(byte[] data, DateTime time) {
        var requests = new TimeStampRequestGenerator();
        requests.SetCertReq(true);
        return CreateTokens(time).Generate(requests.Generate(TspAlgorithms.Sha256, DigestUtilities.CalculateDigest("SHA-256", data)), BigInteger.One, time).GetEncoded();
    }

    /// <summary>Answers a request for a timestamp.</summary>
    internal byte[] Respond(byte[] request) => new TimeStampResponseGenerator(CreateTokens(DateTime.UtcNow), TspAlgorithms.Allowed)
        .Generate(new TimeStampRequest(request), BigInteger.One, DateTime.UtcNow).GetEncoded();

    private TimeStampTokenGenerator CreateTokens(DateTime time) {
        C2paTestSigner signer = CreateSigner(notBefore: time.AddDays(-1), notAfter: time.AddDays(1), usage: "1.3.6.1.5.5.7.3.8");
        var generator = new TimeStampTokenGenerator(signer.PrivateKey, signer.Certificate, TspAlgorithms.Sha256, "1.2.3.4",
            new Org.BouncyCastle.Asn1.Cms.AttributeTable(new Dictionary<DerObjectIdentifier, object> {
                [Org.BouncyCastle.Asn1.Cms.CmsAttributes.SigningTime] = new Org.BouncyCastle.Asn1.Cms.Attribute(Org.BouncyCastle.Asn1.Cms.CmsAttributes.SigningTime, new DerSet(new Org.BouncyCastle.Asn1.Cms.Time(time)))
            }), null);
        generator.SetCertificates(CollectionUtilities.CreateStore(new[] { signer.Certificate }));
        return generator;
    }

    internal byte[] CreateOcspResponse(BcCertificate certificate, bool revoked) {
        var generator = new BasicOcspRespGenerator(new RespID(Name));
        generator.AddResponse(new CertificateID(CertificateID.DigestSha1, Certificate, certificate.SerialNumber),
            revoked ? new RevokedStatus(DateTime.UtcNow.AddHours(-1), CrlReason.KeyCompromise) : CertificateStatus.Good,
            DateTime.UtcNow.AddMinutes(-10), DateTime.UtcNow.AddDays(1), null);
        BasicOcspResp response = generator.Generate(new Asn1SignatureFactory("SHA256withECDSA", _keys.Private), null, DateTime.UtcNow.AddMinutes(-10));
        return new OCSPRespGenerator().Generate(OcspRespStatus.Successful, response).GetEncoded();
    }
}

internal sealed record C2paTestSigner(string Algorithm, AsymmetricKeyParameter PrivateKey, BcCertificate Certificate) {
    internal long CoseAlgorithm => Algorithm switch { "ES256" => -7, "ES384" => -35, "ES512" => -36, "PS256" => -37, "PS384" => -38, "PS512" => -39, _ => -8 };

    internal byte[] Sign(byte[] data) {
        if (Algorithm == "EdDSA") {
            var signer = new Ed25519Signer();
            signer.Init(true, PrivateKey);
            signer.BlockUpdate(data, 0, data.Length);
            return signer.GenerateSignature();
        }
        Func<IDigest> digest = Algorithm.Substring(2) switch { "256" => () => new Sha256Digest(), "384" => () => new Sha384Digest(), _ => () => new Sha512Digest() };
        if (PrivateKey is ECPrivateKeyParameters key) {
            var signer = new ECDsaSigner();
            signer.Init(true, key);
            BigInteger[] parts = signer.GenerateSignature(DigestUtilities.DoFinal(digest(), data));
            int size = (key.Parameters.N.BitLength + 7) / 8;
            return parts.SelectMany(part => Org.BouncyCastle.Utilities.BigIntegers.AsUnsignedByteArray(size, part)).ToArray();
        }
        var pss = new PssSigner(new RsaEngine(), digest(), digest(), digest().GetDigestSize());
        pss.Init(true, PrivateKey);
        pss.BlockUpdate(data, 0, data.Length);
        return pss.GenerateSignature();
    }
}

/// <summary>Writes files with Content Credentials byte by byte, independently of the product code that reads them.</summary>
internal sealed class C2paTestCredential {
    private const int SignatureBoxSize = 6000;
    private const string Uuid = "\0\u0011\0\u0010\u0080\0\0\u00AA\08\u009Bq";
    internal const int PngCarrierOffset = 33;
    internal static readonly byte[] Png = Convert.FromBase64String(
        "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==");
    private int _labels;

    internal C2paTestCredential(C2paTestSigner signer) => Signer = signer;

    internal C2paTestSigner Signer { get; }
    /// <summary>Returns a timestamp token for the data the credential asks to be stamped.</summary>
    internal Func<byte[], byte[]>? Stamp { get; init; }
    internal byte[]? OcspResponse { get; init; }
    /// <summary>Whether the padding of the signature is filled with something other than zeros.</summary>
    internal bool FillPadding { get; init; }

    /// <summary>Signs a PNG whose binding is made for the final size of the credential.</summary>
    internal byte[] SignPng(Func<int, (string Label, object Value)>? createBinding = null, Func<string, byte[], byte[]>? manifests = null,
        params (string Label, object Value)[] more) {
        createBinding ??= length => ("c2pa.hash.data", Map(("alg", "sha256"), ("pad", new byte[8]),
            ("exclusions", new object[] { Map(("start", (long)PngCarrierOffset), ("length", (long)length)) }), ("hash", Sha256(Png))));
        int carrier = 20_000;
        byte[] store = Array.Empty<byte>();
        for (int pass = 0; pass < 2; pass++) {
            _labels = 0;
            string label = NextLabel();
            byte[] manifest = CreateManifest(label, createBinding(carrier), more);
            store = Box("c2pa", "c2pa", manifests == null ? manifest : manifests(label, manifest));
            carrier = store.Length + 12;
        }
        return InsertPng(store);
    }

    /// <summary>Signs a media file. The credential follows the file type box, as producers write it.</summary>
    /// <param name="fileType">Brand of the file, for example <c>avif</c> or <c>isom</c>.</param>
    /// <param name="content">The boxes behind the credential.</param>
    /// <param name="createBinding">Creates the binding from the file with a credential of the final size.</param>
    /// <param name="bindingLabel">Label of the binding.</param>
    internal byte[] SignMedia(string fileType, byte[] content, Func<byte[], object> createBinding, string bindingLabel = "c2pa.hash.bmff.v3") {
        byte[] file = Array.Empty<byte>();
        for (int pass = 0; pass < 3; pass++) {
            _labels = 0;
            byte[] manifest = CreateManifest(NextLabel(), (bindingLabel, createBinding(file)));
            file = Join(PlainBox("ftyp", Encoding.ASCII.GetBytes(fileType + "\0\0\0\0" + fileType)),
                MediaCredential("manifest", new byte[8], Box("c2pa", "c2pa", manifest), new byte[40]), content);
        }
        return file;
    }

    internal static byte[] MediaCredential(string purpose, params byte[][] content) => PlainBox("uuid", Join(
        new byte[] { 0xD8, 0xFE, 0xC3, 0xD6, 0x1B, 0x0E, 0x48, 0x3C, 0x92, 0x97, 0x58, 0x28, 0x87, 0x7E, 0xC4, 0x81, 0, 0, 0, 0 },
        Encoding.ASCII.GetBytes(purpose + "\0"), Join(content)));

    /// <summary>References the claim lists in addition to those of its assertions.</summary>
    internal object[] ExtraReferences { get; set; } = Array.Empty<object>();

    internal string NextLabel() => "urn:c2pa:test-" + ++_labels;

    internal static byte[] InsertPng(byte[] store) =>
        Join(Png.Take(PngCarrierOffset).ToArray(), BigEndian(store.Length), Encoding.ASCII.GetBytes("caBX"), store,
            BigEndian(unchecked((int)OfficeIMO.Drawing.OfficeCrc32.Compute(Join(Encoding.ASCII.GetBytes("caBX"), store), 0, store.Length + 4))), Png.Skip(PngCarrierOffset).ToArray());

    internal byte[] CreateManifest(string label, (string Label, object Value) binding, params (string Label, object Value)[] more) {
        var assertions = new List<(string Label, object Value)> {
            ("c2pa.actions.v2", Map(("actions", new object[] { Map(("action", "c2pa.created"), ("digitalSourceType", "http://cv.iptc.org/newscodes/digitalsourcetype/digitalCapture")) }))),
            binding
        };
        assertions.AddRange(more);
        List<(string Label, byte[] Box)> boxes = assertions.Select(item => (item.Label, Box: Box("cbor", item.Label, Content(item.Value)))).ToList();
        byte[] claim = Cbor(Map(("instanceID", "xmp:iid:test"), ("alg", "sha256"), ("claim_generator_info", Map(("name", "Test"))),
            ("signature", "self#jumbf=c2pa.signature"), ("created_assertions", boxes.Select(item => (object)Reference("c2pa.assertions/" + item.Label, item.Box)).Concat(ExtraReferences).ToArray())));
        return Box("c2ma", label, Box("c2as", "c2pa.assertions", boxes.Select(item => item.Box).ToArray()),
            Box("c2cl", "c2pa.claim.v2", ContentBytes(claim)), Box("c2cs", "c2pa.signature", ContentBytes(SignClaim(claim))));
    }

    private byte[] SignClaim(byte[] claim) {
        byte[] header = Cbor(new Dictionary<object, object> { [1L] = Signer.CoseAlgorithm, [33L] = new object[] { Signer.Certificate.GetEncoded() } });
        byte[] signature = Signer.Sign(Cbor(new object[] { "Signature1", header, Array.Empty<byte>(), claim }));
        var unprotected = new Dictionary<object, object>();
        if (Stamp != null) {
            byte[] token = Stamp(Cbor(new object[] { "CounterSignature", header, Array.Empty<byte>(), Cbor(signature) }));
            unprotected["sigTst2"] = Map(("tstTokens", new object[] { Map(("val", token)) }));
        }
        if (OcspResponse != null) unprotected["rVals"] = Map(("ocspVals", new object[] { OcspResponse }));
        // The padding keeps the size constant, so the binding can be written before the signature exists.
        unprotected["pad"] = new byte[300];
        int size = CreateSign1().Length;
        unprotected["pad"] = Enumerable.Repeat((byte)(FillPadding ? 1 : 0), SignatureBoxSize - size + 300).ToArray();
        return CreateSign1();

        byte[] CreateSign1() => Join(new byte[] { 0xD2, 0x84 }, Cbor(header), Cbor(unprotected), new byte[] { 0xF6 }, Cbor(signature));
    }

    internal static Dictionary<object, object> Reference(string path, byte[] box) =>
        Map(("url", "self#jumbf=" + path), ("hash", Sha256(box.Skip(8).ToArray())));

    internal static byte[] Box(string type, string label, params byte[][] content) {
        byte[] uuid = Join(Encoding.ASCII.GetBytes(type), Uuid.Select(value => (byte)value).ToArray());
        byte[] description = PlainBox("jumd", Join(uuid, new byte[] { 3 }, Encoding.ASCII.GetBytes(label), new byte[1]));
        return PlainBox("jumb", Join(new[] { description }.Concat(content).ToArray()));
    }

    private static byte[] Content(object value) => ContentBytes(Cbor(value));

    private static byte[] ContentBytes(byte[] cbor) => PlainBox("cbor", cbor);

    internal static byte[] PlainBox(string type, byte[] content) => Join(BigEndian(content.Length + 8), Encoding.ASCII.GetBytes(type), content);

    internal static byte[] Sha256(byte[] data) => DigestUtilities.CalculateDigest("SHA-256", data);

    internal static byte[] Join(params byte[][] parts) => parts.SelectMany(part => part).ToArray();

    private static byte[] BigEndian(int value) => new[] { (byte)(value >> 24), (byte)(value >> 16), (byte)(value >> 8), (byte)value };

    internal static Dictionary<object, object> Map(params (string Key, object Value)[] entries) => entries.ToDictionary(entry => (object)entry.Key, entry => entry.Value);

    internal static byte[] Cbor(object value) {
        using var output = new MemoryStream();
        Write(value);
        return output.ToArray();

        void Head(int major, long argument) {
            int size = argument < 24 ? 0 : argument <= byte.MaxValue ? 1 : argument <= ushort.MaxValue ? 2 : 4;
            output.WriteByte((byte)(major << 5 | (size == 0 ? (int)argument : size == 1 ? 24 : size == 2 ? 25 : 26)));
            for (int index = size - 1; index >= 0; index--) output.WriteByte((byte)(argument >> (index * 8)));
        }

        void Write(object item) {
            switch (item) {
                case long number when number < 0: Head(1, -1 - number); break;
                case long number: Head(0, number); break;
                case byte[] bytes: Head(2, bytes.Length); output.Write(bytes, 0, bytes.Length); break;
                case string text: byte[] encoded = Encoding.UTF8.GetBytes(text); Head(3, encoded.Length); output.Write(encoded, 0, encoded.Length); break;
                case object[] list: Head(4, list.Length); foreach (object entry in list) Write(entry); break;
                case Dictionary<object, object> map: Head(5, map.Count); foreach (KeyValuePair<object, object> entry in map) { Write(entry.Key); Write(entry.Value); } break;
                default: throw new NotSupportedException(item.GetType().Name);
            }
        }
    }
}
