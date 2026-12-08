using System.Security.Cryptography.X509Certificates;
using OfficeIMO.Security;

namespace OfficeIMO.TestSupport;

/// <summary>Delegates to the default provider and throws the configured exception from one operation.</summary>
internal sealed class FailingSecurityProvider : IOfficeSecurityProvider {
    private readonly IOfficeSecurityProvider _inner = OfficeSecurityProvider.Default;
    public Exception? VerifyTimestampFailure { get; set; }
    public Exception? CreateXmlSignatureFailure { get; set; }

    public string Name => "Failing test provider";
    public byte[] SignCmsDetached(byte[] content, X509Certificate2 signingCertificate, CmsSigningOptions? options = null,
        IEnumerable<X509Certificate2>? certificateChain = null) =>
        _inner.SignCmsDetached(content, signingCertificate, options, certificateChain);
    public byte[] SignCmsEncapsulated(byte[] content, X509Certificate2 signingCertificate, CmsSigningOptions? options = null,
        IEnumerable<X509Certificate2>? certificateChain = null) =>
        _inner.SignCmsEncapsulated(content, signingCertificate, options, certificateChain);
    public CmsVerificationResult VerifyCms(byte[] encodedCms, CmsVerificationOptions? options = null,
        CertificateValidationPurpose signerCertificatePurpose = CertificateValidationPurpose.DocumentSigning) =>
        _inner.VerifyCms(encodedCms, options, signerCertificatePurpose);
    public CmsVerificationResult VerifyCmsDetached(byte[] encodedCms, byte[] detachedContent, CmsVerificationOptions? options = null,
        CertificateValidationPurpose signerCertificatePurpose = CertificateValidationPurpose.DocumentSigning) =>
        _inner.VerifyCmsDetached(encodedCms, detachedContent, options, signerCertificatePurpose);
    public ICmsVerificationSession CreateCmsVerificationSession(CmsVerificationOptions options) =>
        _inner.CreateCmsVerificationSession(options);
    public byte[] EncryptCms(byte[] content, IEnumerable<X509Certificate2> recipients, CmsEnvelopeOptions? options = null) =>
        _inner.EncryptCms(content, recipients, options);
    public CmsDecryptionResult DecryptCms(byte[] encodedCms, X509Certificate2 recipientCertificate, CmsEnvelopeOptions? options = null) =>
        _inner.DecryptCms(encodedCms, recipientCertificate, options);
    public CertificateTrustValidationResult ValidateCertificate(X509Certificate2 certificate,
        IEnumerable<X509Certificate2>? additionalCertificates = null, CertificateValidationOptions? options = null,
        CertificateValidationPurpose purpose = CertificateValidationPurpose.DocumentSigning) =>
        _inner.ValidateCertificate(certificate, additionalCertificates, options, purpose);
    public Rfc3161TimestampVerificationResult VerifyTimestamp(byte[] encodedToken, byte[] timestampedData,
        CertificateValidationOptions? certificateOptions = null, long maxEncodedBytes = 16L * 1024L * 1024L, int maxCertificates = 64) =>
        VerifyTimestampFailure != null
            ? throw VerifyTimestampFailure
            : _inner.VerifyTimestamp(encodedToken, timestampedData, certificateOptions, maxEncodedBytes, maxCertificates);
    public byte[] CreateXmlSignature(XmlDigitalSignatureCreationRequest request) =>
        CreateXmlSignatureFailure != null ? throw CreateXmlSignatureFailure : _inner.CreateXmlSignature(request);
    public XmlDigitalSignatureVerificationResult VerifyXmlSignature(XmlDigitalSignatureVerificationRequest request) =>
        _inner.VerifyXmlSignature(request);
    public byte[] CanonicalizeXml(byte[] xml, string algorithm, string? inclusiveNamespacesPrefixList = null,
        long maxOutputBytes = 16L * 1024L * 1024L) =>
        _inner.CanonicalizeXml(xml, algorithm, inclusiveNamespacesPrefixList, maxOutputBytes);
    public byte[] NormalizeAsn1Object(byte[] encoded, bool allowTrailingZeroPadding, long maxEncodedBytes) =>
        _inner.NormalizeAsn1Object(encoded, allowTrailingZeroPadding, maxEncodedBytes);
}
