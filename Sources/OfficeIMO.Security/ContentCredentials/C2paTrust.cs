using System.Text;
using OfficeIMO.Provenance;
using Org.BouncyCastle.Asn1;
using Org.BouncyCastle.Asn1.Pkcs;
using Org.BouncyCastle.Asn1.X509;
using Org.BouncyCastle.Crypto.Parameters;
using Org.BouncyCastle.Pkix;
using Org.BouncyCastle.X509;

namespace OfficeIMO.Security;

internal enum C2paPathStatus { Trusted, OutsideValidity, NotTrusted }

/// <summary>A certificate path from a signer to a supplied trust anchor, the anchor included.</summary>
internal readonly record struct C2paPath(C2paPathStatus Status, IReadOnlyList<X509Certificate> Certificates, string? Problem);

/// <summary>The caller's trust anchors, allowed certificates and accepted key purposes, plus the C2PA certificate rules.</summary>
internal sealed class C2paTrust {
    private const long MaximumTrustFileBytes = 16L * 1024 * 1024;
    private const int MaximumCertificates = 10_000;
    private const int MaximumPathLength = 10;
    private const int MinimumRsaBits = 2048;
    private const int MaximumRsaBits = 16_384;
    private const string AnyExtendedKeyUsage = "2.5.29.37.0";
    private const string TimestampingUsage = "1.3.6.1.5.5.7.3.8";
    private const string OcspSigningUsage = "1.3.6.1.5.5.7.3.9";
    // C2PA claim signing, email protection and document signing: the key purposes the specification names.
    private static readonly string[] DefaultUsages = { "1.3.6.1.4.1.62558.2.1", "1.3.6.1.5.5.7.3.4", "1.3.6.1.5.5.7.3.36" };
    private static readonly HashSet<string> SignatureAlgorithms = new(StringComparer.Ordinal) {
        "1.2.840.10045.4.3.2", "1.2.840.10045.4.3.3", "1.2.840.10045.4.3.4",       // ECDSA with SHA-256, SHA-384, SHA-512
        "1.2.840.113549.1.1.11", "1.2.840.113549.1.1.12", "1.2.840.113549.1.1.13", // RSA PKCS#1 with SHA-256, SHA-384, SHA-512
        "1.3.101.112"                                                              // Ed25519
    };
    private static readonly HashSet<string> Curves = new(StringComparer.Ordinal) {
        "1.2.840.10045.3.1.7", "1.3.132.0.34", "1.3.132.0.35"                      // P-256, P-384, P-521
    };
    private static readonly HashSet<string> Digests = new(StringComparer.Ordinal) {
        "2.16.840.1.101.3.4.2.1", "2.16.840.1.101.3.4.2.2", "2.16.840.1.101.3.4.2.3" // SHA-256, SHA-384, SHA-512
    };
    private readonly List<X509Certificate> _anchors;
    private readonly List<X509Certificate> _allowed;
    private readonly HashSet<string> _usages;

    private C2paTrust(List<X509Certificate> anchors, List<X509Certificate> allowed, IEnumerable<string> usages) {
        _anchors = anchors;
        _allowed = allowed;
        _usages = new HashSet<string>(usages, StringComparer.Ordinal);
    }

    // Reading an RSA key includes costly primality checks, and one history names the same certificates again and again.
    private readonly Dictionary<X509Certificate, X509Certificate> _known = new();

    internal bool IsConfigured => _anchors.Count + _allowed.Count > 0;

    internal static C2paTrust Load(OfficeProvenanceVerificationOptions options) => new(
        ReadCertificates(options.TrustAnchorsPath, "trust anchor list"),
        ReadCertificates(options.AllowedListPath, "allowed certificate list"),
        options.TrustConfigurationPath == null ? DefaultUsages : ReadUsages(options.TrustConfigurationPath));

    internal static bool IsAllowedDigest(string oid) => Digests.Contains(oid);

    private static byte[] ReadFile(string path, string description) {
        if (Uri.TryCreate(path, UriKind.Absolute, out Uri? uri) && !uri.IsFile) {
            throw new ArgumentException("The " + description + " must be a local file; the built-in verifier does not download trust material.");
        }
        string fullPath = Path.GetFullPath(path);
        if (!File.Exists(fullPath)) throw new FileNotFoundException("The " + description + " was not found.", path);
        using FileStream stream = File.OpenRead(fullPath);
        if (stream.Length > MaximumTrustFileBytes) throw new InvalidDataException("The " + description + " is larger than 16 MiB.");
        return OfficeProvenanceBinary.ReadBounded(stream, MaximumTrustFileBytes);
    }

    private static List<X509Certificate> ReadCertificates(string? path, string description) {
        var certificates = new List<X509Certificate>();
        if (path == null) return certificates;
        const string begin = "-----BEGIN CERTIFICATE-----", end = "-----END CERTIFICATE-----";
        string text = Encoding.ASCII.GetString(ReadFile(path, description));
        int cursor = 0;
        while ((cursor = text.IndexOf(begin, cursor, StringComparison.Ordinal)) >= 0) {
            int start = cursor + begin.Length;
            int stop = text.IndexOf(end, start, StringComparison.Ordinal);
            if (stop < 0 || certificates.Count >= MaximumCertificates) throw new InvalidDataException("The " + description + " could not be read.");
            try {
                certificates.Add(Parse(Convert.FromBase64String(text.Substring(start, stop - start))));
            } catch (Exception exception) when (exception is FormatException or InvalidDataException) {
                throw new InvalidDataException("The " + description + " contains a certificate that could not be read.", exception);
            }
            cursor = stop + end.Length;
        }
        if (certificates.Count == 0) throw new InvalidDataException("The " + description + " contains no PEM certificates.");
        return certificates;
    }

    private static List<string> ReadUsages(string path) {
        var usages = new List<string>();
        foreach (string raw in Encoding.ASCII.GetString(ReadFile(path, "trust configuration")).Split('\n')) {
            string line = raw.Trim();
            if (line.Length == 0 || line.StartsWith("//", StringComparison.Ordinal) || line[0] == '#') continue;
            if (!DerObjectIdentifier.TryFromID(line, out _)) {
                throw new InvalidDataException("The trust configuration must list one extended key usage OID per line.");
            }
            usages.Add(line);
        }
        if (usages.Count == 0) throw new InvalidDataException("The trust configuration lists no extended key usages.");
        return usages;
    }

    internal static X509Certificate Parse(byte[] encoded) {
        try {
            return new X509Certificate(encoded);
        } catch (Exception exception) when (exception is not OutOfMemoryException) {
            throw new InvalidDataException("A certificate could not be read.", exception);
        }
    }

    /// <summary>
    /// Returns the copy of a certificate that was read before, so its key is parsed only once. The first time, every field
    /// the rules look at is read, so a damaged certificate fails here and not in the middle of a check.
    /// </summary>
    internal X509Certificate Share(X509Certificate certificate) {
        try {
            if (_known.TryGetValue(certificate, out X509Certificate? known)) return known;
            _ = (certificate.IssuerDN, certificate.SubjectDN, certificate.NotBefore, certificate.NotAfter, certificate.GetBasicConstraints(),
                certificate.GetKeyUsage(), certificate.GetExtendedKeyUsage(), certificate.CertificateStructure.TbsCertificate.IssuerUniqueID);
            return _known[certificate] = certificate;
        } catch (Exception exception) when (exception is not OutOfMemoryException) {
            throw new InvalidDataException("A certificate could not be read.", exception);
        }
    }

    internal bool IsAllowed(X509Certificate certificate) => _allowed.Any(certificate.Equals);

    /// <summary>Checks the C2PA profile for a claim-signing certificate. Returns the first problem, or null.</summary>
    internal string? CheckSigner(X509Certificate certificate) {
        string? problem = CheckCommon(certificate);
        if (problem != null) return problem;
        if (certificate.GetBasicConstraints() >= 0) return "it is a certificate authority certificate";
        bool[]? keyUsage = certificate.GetKeyUsage();
        if (!HasUsage(keyUsage, 0)) return "its key usage does not allow digital signatures";
        if (HasUsage(keyUsage, 5)) return "its key usage allows signing certificates";
        IList<DerObjectIdentifier>? extended = certificate.GetExtendedKeyUsage();
        if (extended == null || extended.Count == 0) return "it has no extended key usage";
        var usages = new HashSet<string>(extended.Select(usage => usage.Id), StringComparer.Ordinal);
        if (usages.Contains(AnyExtendedKeyUsage)) return "it allows any extended key usage";
        if ((usages.Contains(TimestampingUsage) || usages.Contains(OcspSigningUsage)) && usages.Count > 1) {
            return "it combines timestamping or OCSP signing with another key usage";
        }
        if (!usages.Overlaps(_usages)) return "its extended key usage is not accepted for signing Content Credentials";
        return certificate.GetExtensionValue(X509Extensions.AuthorityKeyIdentifier) == null &&
            !certificate.IssuerDN.Equivalent(certificate.SubjectDN) ? "it has no authority key identifier" : null;
    }

    /// <summary>Checks the C2PA profile for a timestamping certificate; its extended key usage is checked with the token.</summary>
    internal static string? CheckTimestampAuthority(X509Certificate certificate) =>
        CheckCommon(certificate) ?? (certificate.GetBasicConstraints() >= 0 ? "it is a certificate authority certificate" : null);

    private static string? CheckAuthority(X509Certificate certificate) {
        string? problem = CheckCommon(certificate);
        if (problem != null) return problem;
        if (certificate.GetBasicConstraints() < 0) return "it is not a certificate authority certificate";
        return HasUsage(certificate.GetKeyUsage(), 5) ? null : "its key usage does not allow signing certificates";
    }

    private static string? CheckCommon(X509Certificate certificate) {
        if (certificate.Version != 3) return "it is not an X.509 version 3 certificate";
        TbsCertificateStructure body = certificate.CertificateStructure.TbsCertificate;
        if (body.IssuerUniqueID != null || body.SubjectUniqueID != null) return "it uses unique identifiers";
        if (!HasAllowedSignatureAlgorithm(certificate)) return "its signature algorithm is not allowed";
        return CheckKey(certificate);
    }

    private static bool HasAllowedSignatureAlgorithm(X509Certificate certificate) {
        AlgorithmIdentifier algorithm = certificate.CertificateStructure.SignatureAlgorithm;
        if (SignatureAlgorithms.Contains(algorithm.Algorithm.Id)) return true;
        if (!algorithm.Algorithm.Equals(PkcsObjectIdentifiers.IdRsassaPss) || algorithm.Parameters == null) return false;
        try {
            RsassaPssParameters parameters = RsassaPssParameters.GetInstance(algorithm.Parameters);
            return parameters.MaskGenAlgorithm.Algorithm.Equals(PkcsObjectIdentifiers.IdMgf1) &&
                Digests.Contains(parameters.HashAlgorithm.Algorithm.Id) &&
                AlgorithmIdentifier.GetInstance(parameters.MaskGenAlgorithm.Parameters).Algorithm.Equals(parameters.HashAlgorithm.Algorithm);
        } catch (Exception exception) when (exception is ArgumentException or InvalidCastException or IOException) {
            return false;
        }
    }

    /// <summary>Returns why a certificate's public key may not be used, or null.</summary>
    internal static string? CheckKey(X509Certificate certificate) {
        try {
            return certificate.GetPublicKey() switch {
                ECPublicKeyParameters key when key.PublicKeyParamSet != null && Curves.Contains(key.PublicKeyParamSet.Id) => null,
                RsaKeyParameters key when key.Modulus.BitLength is >= MinimumRsaBits and <= MaximumRsaBits => null,
                Ed25519PublicKeyParameters => null,
                _ => "its public key type or size is not allowed"
            };
        } catch (Exception exception) when (exception is not OutOfMemoryException) {
            return "its public key cannot be read";
        }
    }

    private static bool HasUsage(bool[]? usage, int bit) => usage != null && usage.Length > bit && usage[bit];

    /// <summary>
    /// Finds a path from a certificate to a trust anchor and validates it at one point in time (RFC 5280), without
    /// revocation and without the platform's certificate stores or the network.
    /// </summary>
    internal C2paPath BuildPath(X509Certificate leaf, IReadOnlyList<X509Certificate> pool, DateTime time, C2paWorkBudget budget) {
        C2paPath? best = null;
        foreach (List<X509Certificate> path in FindPaths(new List<X509Certificate> { leaf }, pool, budget)) {
            C2paPath candidate = ValidatePath(path, time);
            if (candidate.Status == C2paPathStatus.Trusted) return candidate;
            if (best == null || best.Value.Status == C2paPathStatus.NotTrusted) best = candidate;
        }
        return best ?? new C2paPath(C2paPathStatus.NotTrusted, new[] { leaf }, null);
    }

    private IEnumerable<List<X509Certificate>> FindPaths(List<X509Certificate> path, IReadOnlyList<X509Certificate> pool, C2paWorkBudget budget) {
        X509Certificate current = path[path.Count - 1];
        foreach (X509Certificate anchor in _anchors) {
            if (IsIssuer(anchor, current, budget)) yield return new List<X509Certificate>(path) { anchor };
        }
        if (path.Count >= MaximumPathLength) yield break;
        foreach (X509Certificate candidate in pool) {
            if (path.Contains(candidate) || !IsIssuer(candidate, current, budget)) continue;
            foreach (List<X509Certificate> found in FindPaths(new List<X509Certificate>(path) { candidate }, pool, budget)) yield return found;
        }
    }

    internal static bool IsIssuer(X509Certificate issuer, X509Certificate subject, C2paWorkBudget budget) {
        if (!subject.IssuerDN.Equivalent(issuer.SubjectDN, inOrder: true) || CheckKey(issuer) != null) return false;
        budget.SignatureCheck();
        return CertificateRevocationEvaluator.IsSignedBy(subject, issuer);
    }

    private static C2paPath ValidatePath(List<X509Certificate> path, DateTime time) {
        foreach (X509Certificate certificate in path) {
            if (!IsValidAt(certificate, time)) {
                return new C2paPath(C2paPathStatus.OutsideValidity, path, "'" + Name(certificate) + "' was not valid at that time");
            }
        }
        for (int index = 1; index < path.Count - 1; index++) {
            string? problem = CheckAuthority(path[index]);
            if (problem != null) return new C2paPath(C2paPathStatus.NotTrusted, path, "'" + Name(path[index]) + "' cannot be used because " + problem);
        }
        try {
            var parameters = new PkixParameters(new HashSet<TrustAnchor> { new TrustAnchor(path[path.Count - 1], null) }) {
                IsRevocationEnabled = false,
                Date = time
            };
            new PkixCertPathValidator().Validate(new PkixCertPath(path.Take(path.Count - 1).ToList()), parameters);
            return new C2paPath(C2paPathStatus.Trusted, path, null);
        } catch (Exception exception) when (exception is not OutOfMemoryException) {
            return new C2paPath(C2paPathStatus.NotTrusted, path, exception.Message);
        }
    }

    internal static bool IsValidAt(X509Certificate certificate, DateTime time) =>
        time >= certificate.NotBefore.ToUniversalTime() && time <= certificate.NotAfter.ToUniversalTime();

    internal static string Name(X509Certificate certificate) =>
        OfficeX509Name.TryRead(certificate.GetEncoded(), out string? subject, out _) && subject != null ? subject : certificate.SubjectDN.ToString();
}
