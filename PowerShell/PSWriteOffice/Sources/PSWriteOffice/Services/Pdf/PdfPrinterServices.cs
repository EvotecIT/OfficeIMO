#if !FRAMEWORK
using System.Management.Automation;
using OfficeIMO.Workflows;

namespace PSWriteOffice.Services.Pdf;

/// <summary>Creates the printer service for a cmdlet call, with the credentials and pinned certificates the caller passed.</summary>
internal static class PdfPrinterServices {
    internal static PdfPrinterService Create(PSCredential? credential, string[]? trustedCertificateFingerprints) {
        var options = new PdfPrinterServiceOptions { Credentials = credential?.GetNetworkCredential() };
        foreach (string fingerprint in trustedCertificateFingerprints ?? Array.Empty<string>()) options.TrustedCertificateFingerprints.Add(fingerprint);
        return new PdfPrinterService(options);
    }
}
#endif
