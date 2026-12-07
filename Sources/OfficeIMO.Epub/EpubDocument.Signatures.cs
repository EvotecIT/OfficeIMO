using System.Security.Cryptography.X509Certificates;
using OfficeIMO.Security;

namespace OfficeIMO.Epub;

public sealed partial class EpubDocument {
    /// <summary>Validates META-INF/signatures.xml and signed EPUB entry digests through an explicit provider.</summary>
    public static OfficeXmlPackageSignatureValidationReport ValidateSignatures(
        string filePath,
        IOfficeSecurityProvider securityProvider,
        OfficeXmlPackageSignatureOptions? options = null) =>
        OfficeXmlPackageSignatureService.Validate(
            filePath, OfficeXmlPackageSignatureFormat.Epub, securityProvider, options);

    /// <summary>
    /// Creates, validates, and atomically commits an EPUB XML package signature.
    /// Throws only for caller errors (missing arguments or file, invalid limits, a certificate without a private key);
    /// every other failure is reported in the result and leaves the file unchanged.
    /// </summary>
    public static OfficeXmlPackageSigningResult SignPackage(
        string filePath,
        IOfficeSecurityProvider securityProvider,
        X509Certificate2 signingCertificate,
        OfficeXmlPackageSignatureOptions? options = null) =>
        OfficeXmlPackageSignatureService.Sign(
            filePath, OfficeXmlPackageSignatureFormat.Epub,
            securityProvider, signingCertificate, options);
}
