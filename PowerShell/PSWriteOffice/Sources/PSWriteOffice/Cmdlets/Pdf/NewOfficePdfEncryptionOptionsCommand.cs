using System.Collections;
using System.Management.Automation;
using OfficeIMO.Pdf;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.Pdf;

/// <summary>Creates PDF encryption settings; Protect-OfficeDocument supplies the actual passwords.</summary>
/// <example><summary>Select AES-256 while leaving metadata readable.</summary><code>$options = New-OfficePdfEncryptionOptions -Algorithm Aes256 -NoMetadataEncryption
/// Protect-OfficeDocument -Path ./Report.pdf -Encrypt -Password $password -Options $options</code></example>
/// <example>
///   <summary>Protect board packs and keep them indexable.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$openPassword = Read-Host -Prompt 'Open password' -AsSecureString
/// $ownerPassword = Read-Host -Prompt 'Permissions password' -AsSecureString
/// $pdf = New-OfficePdfEncryptionOptions -NoMetadataEncryption
/// Get-ChildItem -Path .\Board -Filter *.pdf |
///     Protect-OfficeDocument -Encrypt -Password $openPassword -Restriction Copy, Modify -RestrictionPassword $ownerPassword -Options $pdf</code>
///   <para>Encrypts every board pack, withholds copying and editing, and leaves the metadata readable so the document index still shows titles and authors.</para>
/// </example>
[Cmdlet(VerbsCommon.New, "OfficePdfEncryptionOptions", DefaultParameterSetName = "Default")]
[OutputType(typeof(Hashtable))]
public sealed class NewOfficePdfEncryptionOptionsCommand : OfficeCmdlet {
    /// <summary>Native PDF Standard encryption algorithm.</summary>
    [Parameter(ParameterSetName = "Default")]
    public PdfStandardEncryptionAlgorithm Algorithm { get; set; } = PdfStandardEncryptionAlgorithm.Aes256;
    /// <summary>Leave document metadata unencrypted.</summary>
    [Parameter(ParameterSetName = "Default")]
    public SwitchParameter NoMetadataEncryption { get; set; }
    /// <inheritdoc />
    protected override void ProcessRecord() {
        WriteObject(new Hashtable(System.StringComparer.OrdinalIgnoreCase) {
            ["Algorithm"] = Algorithm,
            ["EncryptMetadata"] = !NoMetadataEncryption.IsPresent
        });
    }
}
