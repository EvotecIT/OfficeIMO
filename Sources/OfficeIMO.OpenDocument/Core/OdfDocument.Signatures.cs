using System.Security.Cryptography.X509Certificates;
using OfficeIMO.Security;

namespace OfficeIMO.OpenDocument;

public abstract partial class OdfDocument {
    /// <summary>Validates META-INF/documentsignatures.xml and signed package-entry digests through an explicit provider.</summary>
    public static OfficeXmlPackageSignatureValidationReport ValidateSignatures(
        string filePath,
        IOfficeSecurityProvider securityProvider,
        OfficeXmlPackageSignatureOptions? options = null) =>
        OfficeXmlPackageSignatureService.Validate(
            filePath, OfficeXmlPackageSignatureFormat.OpenDocument, securityProvider, options);

    /// <summary>
    /// Creates, validates, and atomically commits an ODF XML package signature.
    /// Throws only for caller errors (missing arguments or file, invalid limits, a certificate without a private key);
    /// every other failure is reported in the result and leaves the file unchanged.
    /// </summary>
    public static OfficeXmlPackageSigningResult SignPackage(
        string filePath,
        IOfficeSecurityProvider securityProvider,
        X509Certificate2 signingCertificate,
        OfficeXmlPackageSignatureOptions? options = null) =>
        OfficeXmlPackageSignatureService.Sign(
            filePath, OfficeXmlPackageSignatureFormat.OpenDocument,
            securityProvider, signingCertificate, options);
}
