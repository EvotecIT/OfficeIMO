#if !FRAMEWORK
using System.Management.Automation;
using OfficeIMO.Workflows;

namespace PSWriteOffice.Services.Pdf;

/// <summary>Creates the printer service for a cmdlet call, with the credentials and pinned certificates the caller passed.</summary>
internal static class PdfPrinterServices {
    /// <remarks>The user name is passed as typed: printers that expect DOMAIN\user must receive it whole, not split into domain and user.</remarks>
    internal static PdfPrinterService Create(PSCredential? credential, string[]? trustedCertificateFingerprints) {
        var options = new PdfPrinterServiceOptions { Credentials = credential is null ? null : new System.Net.NetworkCredential(credential.UserName, credential.Password) };
        foreach (string fingerprint in trustedCertificateFingerprints ?? Array.Empty<string>()) options.TrustedCertificateFingerprints.Add(fingerprint);
        return new PdfPrinterService(options);
    }
}
#endif
