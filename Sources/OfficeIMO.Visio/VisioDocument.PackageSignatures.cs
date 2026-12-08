using System.Security.Cryptography.X509Certificates;
using OfficeIMO.Security;

namespace OfficeIMO.Visio;

public partial class VisioDocument {
    /// <summary>Inspects a saved VSDX package through the shared dependency-light OPC signature engine.</summary>
    public static OfficePackageSignatureInfo InspectSignatures(
        string filePath,
        OfficePackageSignatureInspectionOptions? options = null) =>
        OfficePackageSignatureService.Inspect(filePath, options);

    /// <summary>Validates a saved VSDX package through an explicitly supplied security provider.</summary>
    public static OfficePackageSignatureValidationReport ValidateSignatures(
        string filePath,
        IOfficeSecurityProvider securityProvider,
        OfficePackageSignatureValidationOptions? options = null) =>
        OfficePackageSignatureService.Validate(filePath, securityProvider, options);

    /// <summary>
    /// Creates and validates an OPC signature in a saved VSDX package.
    /// Throws only for caller errors (missing arguments or file, invalid limits, a certificate without a private key);
    /// every other failure is reported in the result and leaves the file unchanged.
    /// </summary>
    public static OfficePackageSigningResult SignPackage(
        string filePath,
        IOfficeSecurityProvider securityProvider,
        X509Certificate2 signingCertificate,
        OfficePackageSigningOptions? options = null) =>
        OfficePackageSignatureService.Sign(filePath, securityProvider, signingCertificate, options);
}
