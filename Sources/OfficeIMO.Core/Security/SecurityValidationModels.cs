using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;

namespace OfficeIMO.Security;

/// <summary>Validation state shared by CMS, timestamp, and certificate operations.</summary>
public enum SecurityValidationStatus {
    /// <summary>The check was intentionally not performed.</summary>
    NotPerformed = 0,
    /// <summary>The check completed and accepted the supplied evidence.</summary>
    Valid = 1,
    /// <summary>The check completed and rejected the supplied evidence.</summary>
    Invalid = 2,
    /// <summary>The check could not produce a definitive answer.</summary>
    Indeterminate = 3
}

/// <summary>Stable diagnostic emitted by the neutral security engine.</summary>
public sealed class SecurityFinding {
    /// <summary>Creates a finding.</summary>
    public SecurityFinding(OfficeDiagnosticSeverity severity, string code, string message, int? signerIndex = null) {
        ArgumentException.ThrowIfNullOrWhiteSpace(code);
        Severity = severity;
        Code = code;
        Message = message ?? string.Empty;
        SignerIndex = signerIndex;
    }

    /// <summary>Finding severity.</summary>
    public OfficeDiagnosticSeverity Severity { get; }
    /// <summary>Stable machine-readable code.</summary>
    public string Code { get; }
    /// <summary>Human-readable explanation.</summary>
    public string Message { get; }
    /// <summary>Zero-based CMS signer index when the finding belongs to one signer.</summary>
    public int? SignerIndex { get; }
}

/// <summary>Caller-controlled platform X.509 chain and trust policy.</summary>
[PowerForge.Fluent.Fluent]
public sealed class CertificateValidationOptions {
    /// <summary>Whether to build a platform certificate chain. Defaults to true.</summary>
    public bool ValidateChain { get; set; } = true;
    /// <summary>Revocation mode. Defaults to NoCheck so validation never silently starts network retrieval.</summary>
    public X509RevocationMode RevocationMode { get; set; } = X509RevocationMode.NoCheck;
    /// <summary>Certificate portion covered by revocation checking.</summary>
    public X509RevocationFlag RevocationFlag { get; set; } = X509RevocationFlag.ExcludeRoot;
    /// <summary>Additional platform verification flags.</summary>
    public X509VerificationFlags VerificationFlags { get; set; } = X509VerificationFlags.NoFlag;
    /// <summary>Whether platform chain building must avoid downloading missing issuer certificates. Defaults to true.</summary>
    /// <remarks>
    /// .NET Framework cannot turn these downloads off, so a chain is not built there while this is true. Signing is the
    /// exception: <c>Rfc3161TimestampClient</c> and the check of a new VBA signature let Windows download missing
    /// certificates there unless this was set to true explicitly.
    /// </remarks>
    public bool DisableCertificateDownloads {
        get => _disableCertificateDownloads ?? true;
        set => _disableCertificateDownloads = value;
    }
    /// <summary>Optional verification time. The current system time is used when omitted.</summary>
    public DateTime? VerificationTime { get; set; }
    /// <summary>Maximum platform URL retrieval duration when certificate downloads or revocation policy permit retrieval.</summary>
    public TimeSpan UrlRetrievalTimeout { get; set; } = TimeSpan.FromSeconds(15);
    /// <summary>Additional intermediate, root, signer, TSA, or recipient certificates.</summary>
    public X509Certificate2Collection ExtraCertificates { get; } = new X509Certificate2Collection();
    /// <summary>Optional application trust callback. Return true to accept the built chain under caller policy.</summary>
    public Func<X509Certificate2, X509Chain, bool>? ChainEvaluator { get; set; }

    // Null while the caller has not chosen a value.
    private bool? _disableCertificateDownloads;

    /// <summary>
    /// The policy for a signature or timestamp that this process just created or requested. Where the platform cannot turn
    /// certificate downloads off, the default allows them; a value the caller set always counts.
    /// </summary>
    internal CertificateValidationOptions ForSigning() {
        if (_disableCertificateDownloads.HasValue || CanDisableCertificateDownloads) return this;
        var result = new CertificateValidationOptions {
            ValidateChain = ValidateChain,
            RevocationMode = RevocationMode,
            RevocationFlag = RevocationFlag,
            VerificationFlags = VerificationFlags,
            DisableCertificateDownloads = false,
            VerificationTime = VerificationTime,
            UrlRetrievalTimeout = UrlRetrievalTimeout,
            ChainEvaluator = ChainEvaluator
        };
        result.ExtraCertificates.AddRange(ExtraCertificates);
        return result;
    }

#if NETSTANDARD2_0 || NETFRAMEWORK
    private static readonly bool CanDisableCertificateDownloads =
        typeof(X509ChainPolicy).GetProperty(nameof(DisableCertificateDownloads))?.CanWrite == true;
#else
    private const bool CanDisableCertificateDownloads = true;
#endif
}

/// <summary>Certificate chain and revocation outcome.</summary>
public sealed class CertificateValidationResult {
    /// <summary>Creates certificate-chain and revocation evidence for a provider implementation.</summary>
    public CertificateValidationResult(
        SecurityValidationStatus chainStatus,
        SecurityValidationStatus revocationStatus,
        IReadOnlyList<string> chainStatuses) {
        ChainStatus = chainStatus;
        RevocationStatus = revocationStatus;
        ChainStatuses = chainStatuses;
    }

    /// <summary>Platform chain and caller trust-policy outcome.</summary>
    public SecurityValidationStatus ChainStatus { get; }
    /// <summary>Revocation outcome, kept separate from general chain trust.</summary>
    public SecurityValidationStatus RevocationStatus { get; }
    /// <summary>Platform chain status names and messages.</summary>
    public IReadOnlyList<string> ChainStatuses { get; }
}

/// <summary>Options for CMS SignedData verification.</summary>
[PowerForge.Fluent.Fluent]
public sealed class CmsVerificationOptions {
    /// <summary>Maximum encoded CMS bytes accepted. Defaults to 128 MiB.</summary>
    public long MaxEncodedBytes { get; set; } = 128L * 1024 * 1024;
    /// <summary>Maximum detached or encapsulated content bytes accepted. Defaults to 512 MiB.</summary>
    public long MaxContentBytes { get; set; } = 512L * 1024 * 1024;
    /// <summary>Maximum signer count. Defaults to 32.</summary>
    public int MaxSigners { get; set; } = 32;
    /// <summary>Maximum embedded certificate count. Defaults to 256.</summary>
    public int MaxCertificates { get; set; } = 256;
    /// <summary>Maximum RFC 3161 timestamp-token count across all CMS signers. Defaults to 32.</summary>
    public int MaxTimestampTokens { get; set; } = 32;
    /// <summary>Maximum encoded bytes for one RFC 3161 timestamp token. Defaults to 16 MiB.</summary>
    public long MaxTimestampTokenBytes { get; set; } = 16L * 1024 * 1024;
    /// <summary>Maximum aggregate encoded timestamp-token bytes across all CMS signers. Defaults to 64 MiB.</summary>
    public long MaxTotalTimestampBytes { get; set; } = 64L * 1024 * 1024;
    /// <summary>Whether signature timestamp tokens should be verified. Defaults to true.</summary>
    public bool ValidateTimestamps { get; set; } = true;
    /// <summary>Certificate-chain policy shared by signers and timestamp authorities.</summary>
    public CertificateValidationOptions CertificateValidation {
        get => _certificateValidation;
        set => _certificateValidation = value ?? throw new ArgumentNullException(nameof(value));
    }

    private CertificateValidationOptions _certificateValidation = new CertificateValidationOptions();

    /// <inheritdoc cref="CertificateValidationOptions.ForSigning"/>
    internal CmsVerificationOptions ForSigning() {
        CertificateValidationOptions validation = CertificateValidation.ForSigning();
        return ReferenceEquals(validation, CertificateValidation) ? this : new CmsVerificationOptions {
            MaxEncodedBytes = MaxEncodedBytes,
            MaxContentBytes = MaxContentBytes,
            MaxSigners = MaxSigners,
            MaxCertificates = MaxCertificates,
            MaxTimestampTokens = MaxTimestampTokens,
            MaxTimestampTokenBytes = MaxTimestampTokenBytes,
            MaxTotalTimestampBytes = MaxTotalTimestampBytes,
            ValidateTimestamps = ValidateTimestamps,
            CertificateValidation = validation
        };
    }
}

/// <summary>Options for CMS signing.</summary>
[PowerForge.Fluent.Fluent]
public sealed class CmsSigningOptions {
    /// <summary>Digest algorithm. SHA-256 is the default.</summary>
    public HashAlgorithmName DigestAlgorithm { get; set; } = HashAlgorithmName.SHA256;
    /// <summary>
    /// Optional ASN.1 object identifier for the signed content type. CMS data is used when omitted.
    /// </summary>
    public string? ContentTypeOid { get; set; }
    /// <summary>Creates detached PAdES baseline CMS with signing-certificate-v2 and without CMS signing-time. Requires SHA-256 or stronger.</summary>
    public bool UsePadesBaseline { get; set; }
    /// <summary>
    /// Optional RFC 3161 timestamp provider. Receives a copy of the raw signature value and returns a DER
    /// timestamp token covering that value. The caller owns transport and TSA trust policy; the signer checks
    /// the token signature, TSA certificate profile and imprint before embedding it as an unsigned attribute.
    /// </summary>
    public Func<byte[], byte[]>? SignatureTimestampProvider { get; set; }
    /// <summary>Whether to include the CMS signing-time attribute. Defaults to true; ignored when UsePadesBaseline is true.</summary>
    public bool IncludeSigningTime { get; set; } = true;
    /// <summary>Optional signing time. Current UTC time is used when omitted.</summary>
    public DateTimeOffset? SigningTime { get; set; }
    /// <summary>Whether supplied chain certificates are embedded. Defaults to true.</summary>
    public bool IncludeCertificateChain { get; set; } = true;
    /// <summary>Maximum content bytes accepted. Defaults to 512 MiB.</summary>
    public long MaxContentBytes { get; set; } = 512L * 1024 * 1024;
}

/// <summary>One signer from a CMS SignedData object.</summary>
public sealed class CmsSignerVerificationResult {
    /// <summary>Creates one CMS signer result for a provider implementation.</summary>
    public CmsSignerVerificationResult(
        int signerIndex,
        SecurityValidationStatus signatureStatus,
        SecurityValidationStatus digestStatus,
        CertificateValidationResult certificateValidation,
        SecurityValidationStatus timestampStatus,
        byte[]? signerCertificate,
        string? subject,
        string? issuer,
        string? serialNumber,
        string? thumbprint,
        string digestAlgorithmOid,
        string signatureAlgorithmOid,
        DateTimeOffset? signingTime,
        DateTimeOffset? timestampTime,
        IReadOnlyList<Rfc3161TimestampVerificationResult> timestampTokens,
        IReadOnlyList<SecurityFinding> findings) {
        SignerIndex = signerIndex;
        SignatureStatus = signatureStatus;
        DigestStatus = digestStatus;
        CertificateValidation = certificateValidation;
        TimestampStatus = timestampStatus;
        SignerCertificate = signerCertificate;
        Subject = subject;
        Issuer = issuer;
        SerialNumber = serialNumber;
        Thumbprint = thumbprint;
        DigestAlgorithmOid = digestAlgorithmOid;
        SignatureAlgorithmOid = signatureAlgorithmOid;
        SigningTime = signingTime;
        TimestampTime = timestampTime;
        TimestampTokens = timestampTokens;
        Findings = findings;
    }

    /// <summary>Zero-based signer index.</summary>
    public int SignerIndex { get; }
    /// <summary>Mathematical signature and signed-attribute outcome.</summary>
    public SecurityValidationStatus SignatureStatus { get; }
    /// <summary>Content digest binding outcome.</summary>
    public SecurityValidationStatus DigestStatus { get; }
    /// <summary>Signer certificate trust and revocation outcome.</summary>
    public CertificateValidationResult CertificateValidation { get; }
    /// <summary>Signature timestamp-token outcome.</summary>
    public SecurityValidationStatus TimestampStatus { get; }
    /// <summary>DER signer certificate bytes, when available.</summary>
    public byte[]? SignerCertificate { get; }
    /// <summary>Signer certificate subject.</summary>
    public string? Subject { get; }
    /// <summary>Signer certificate issuer.</summary>
    public string? Issuer { get; }
    /// <summary>Signer certificate serial number.</summary>
    public string? SerialNumber { get; }
    /// <summary>Signer certificate thumbprint.</summary>
    public string? Thumbprint { get; }
    /// <summary>CMS digest algorithm object identifier.</summary>
    public string DigestAlgorithmOid { get; }
    /// <summary>CMS signature algorithm object identifier.</summary>
    public string SignatureAlgorithmOid { get; }
    /// <summary>CMS signing time, when present and validly encoded.</summary>
    public DateTimeOffset? SigningTime { get; }
    /// <summary>Validated signature timestamp time, when present.</summary>
    public DateTimeOffset? TimestampTime { get; }
    /// <summary>Every signature timestamp token found on this signer.</summary>
    public IReadOnlyList<Rfc3161TimestampVerificationResult> TimestampTokens { get; }
    /// <summary>Structured findings scoped to this signer.</summary>
    public IReadOnlyList<SecurityFinding> Findings { get; }
}

/// <summary>Digest embedded in an Authenticode SPC indirect-data content object.</summary>
public sealed class AuthenticodeIndirectDataInfo {
    private readonly byte[] _digest;

    /// <summary>Creates Authenticode indirect-data digest evidence.</summary>
    public AuthenticodeIndirectDataInfo(string digestAlgorithmOid, byte[] digest) {
        DigestAlgorithmOid = digestAlgorithmOid;
        _digest = (byte[])digest.Clone();
    }

    /// <summary>Gets the digest-algorithm object identifier requested from the subject interface package.</summary>
    public string DigestAlgorithmOid { get; }

    /// <summary>Gets a clone of the signed subject digest.</summary>
    public byte[] Digest => (byte[])_digest.Clone();
}

/// <summary>Neutral CMS SignedData verification result.</summary>
public sealed class CmsVerificationResult {
    /// <summary>Creates CMS verification evidence for a provider implementation.</summary>
    public CmsVerificationResult(
        bool parsed,
        bool isDetached,
        string? contentTypeOid,
        byte[]? encapsulatedContent,
        AuthenticodeIndirectDataInfo? authenticodeIndirectData,
        IReadOnlyList<CmsSignerVerificationResult> signers,
        IReadOnlyList<SecurityFinding> findings) {
        Parsed = parsed;
        IsDetached = isDetached;
        ContentTypeOid = contentTypeOid;
        EncapsulatedContent = encapsulatedContent;
        AuthenticodeIndirectData = authenticodeIndirectData;
        Signers = signers;
        Findings = findings;
    }

    /// <summary>Whether the CMS container was decoded.</summary>
    public bool Parsed { get; }
    /// <summary>Whether SignedData omits encapsulated content.</summary>
    public bool IsDetached { get; }
    /// <summary>Encapsulated content type object identifier.</summary>
    public string? ContentTypeOid { get; }
    /// <summary>Cloned encapsulated content, when present.</summary>
    public byte[]? EncapsulatedContent { get; }
    /// <summary>Gets the signed Authenticode subject digest when the encapsulated content uses SPC indirect data.</summary>
    public AuthenticodeIndirectDataInfo? AuthenticodeIndirectData { get; }
    /// <summary>Signer results in encoded order.</summary>
    public IReadOnlyList<CmsSignerVerificationResult> Signers { get; }
    /// <summary>Container-level findings.</summary>
    public IReadOnlyList<SecurityFinding> Findings { get; }
    /// <summary>True only when at least one signer exists and every signer signature and digest is valid.</summary>
    public bool IsCryptographicallyValid => Signers.Count > 0 &&
        Signers.All(static signer => signer.SignatureStatus == SecurityValidationStatus.Valid &&
            signer.DigestStatus == SecurityValidationStatus.Valid);
}

/// <summary>RFC 3161 timestamp-token verification result.</summary>
public sealed class Rfc3161TimestampVerificationResult {
    /// <summary>Creates RFC 3161 verification evidence for a provider implementation.</summary>
    public Rfc3161TimestampVerificationResult(
        SecurityValidationStatus status,
        DateTimeOffset? timestamp,
        string? policyOid,
        string? messageImprintAlgorithmOid,
        byte[]? tsaCertificate,
        CertificateValidationResult certificateValidation,
        IReadOnlyList<SecurityFinding> findings) {
        Status = status;
        Timestamp = timestamp;
        PolicyOid = policyOid;
        MessageImprintAlgorithmOid = messageImprintAlgorithmOid;
        TsaCertificate = tsaCertificate;
        CertificateValidation = certificateValidation;
        Findings = findings;
    }

    /// <summary>Combined token signature, message-imprint, and TSA certificate-validation outcome.</summary>
    public SecurityValidationStatus Status { get; }
    /// <summary>Timestamp generation time.</summary>
    public DateTimeOffset? Timestamp { get; }
    /// <summary>Timestamp policy object identifier.</summary>
    public string? PolicyOid { get; }
    /// <summary>Message-imprint digest algorithm object identifier.</summary>
    public string? MessageImprintAlgorithmOid { get; }
    /// <summary>DER TSA signer certificate bytes.</summary>
    public byte[]? TsaCertificate { get; }
    /// <summary>TSA certificate trust and revocation outcome.</summary>
    public CertificateValidationResult CertificateValidation { get; }
    /// <summary>Structured findings.</summary>
    public IReadOnlyList<SecurityFinding> Findings { get; }
}
