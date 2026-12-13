using System.Management.Automation;
#if !FRAMEWORK
using OfficeIMO.Printing;
#endif

namespace PSWriteOffice.Cmdlets.Pdf;

/// <summary>Connection settings shared by every command that talks to a printer.</summary>
public abstract class OfficePrinterCommandBase : AsyncPSCmdlet {
    /// <summary>User name and password for printers that ask for HTTP Basic or Digest authentication. They are sent only over ipps:// or to the CUPS scheduler on this computer, unless AllowUnencryptedCredentials is set.</summary>
    [Parameter] [System.Management.Automation.Credential] public PSCredential? Credential { get; set; }

    /// <summary>Send the credentials to a printer reached over unencrypted ipp:// as well. Basic authentication then exposes the password on the network.</summary>
    [Parameter] public SwitchParameter AllowUnencryptedCredentials { get; set; }

    /// <summary>Refuse every connection this command makes to a printer that is not encrypted. Installed Windows and CUPS queues stay available: the operating system controls the connection from a queue to its device, and the CUPS scheduler on this computer is always allowed.</summary>
    [Parameter] public SwitchParameter RequireEncryption { get; set; }

    /// <summary>SHA-256 fingerprints of self-signed ipps:// printer certificates to trust, as shown in the error for an untrusted certificate.</summary>
    [Parameter] public string[]? TrustedCertificateFingerprint { get; set; }

#if !FRAMEWORK
    /// <remarks>The user name is passed as typed: printers that expect DOMAIN\user must receive it whole, not split into domain and user.</remarks>
    internal PrintService CreatePrintService() {
        var options = new PrintServiceOptions {
            Credentials = Credential is null ? null : new System.Net.NetworkCredential(Credential.UserName, Credential.Password),
            AllowUnencryptedCredentials = AllowUnencryptedCredentials, RequireEncryption = RequireEncryption
        };
        foreach (string fingerprint in TrustedCertificateFingerprint ?? Array.Empty<string>()) options.TrustedCertificateFingerprints.Add(fingerprint);
        return new PrintService(options);
    }
#endif
}
