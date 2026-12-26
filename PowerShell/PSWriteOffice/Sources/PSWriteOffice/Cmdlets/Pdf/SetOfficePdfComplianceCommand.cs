using System.Management.Automation;
using OfficeIMO.Pdf;
using PSWriteOffice.Services.Pdf;

namespace PSWriteOffice.Cmdlets.Pdf;

/// <summary>Sets generated PDF compliance profile and readiness groundwork.</summary>
/// <example>
///   <summary>Configure PDF/A groundwork before saving.</summary>
///   <code>$path = '.\Examples\Documents\PdfCompliance.pdf'
/// New-OfficePdf -Path $path {
///     Set-OfficePdfCompliance -Profile PdfA3B -Groundwork -Language 'en-US'
///     Add-OfficePdfHeading -Text 'Compliance-ready report'
/// }
/// Test-OfficeDocument -Path $path -Check Compliance -Options @{ Profile = 'PdfA3B' }</code>
///   <para>Applies OfficeIMO.Pdf compliance groundwork during composition, saves the PDF, then inspects the saved file.</para>
/// </example>
/// <example>
///   <summary>Create an accessible report and check it.</summary>
///   <code>$services = @(
///     [pscustomobject]@{ Service = 'Identity'; Owner = 'Platform'; Availability = 99.98; Incidents = 0; Status = 'Healthy' }
///     [pscustomobject]@{ Service = 'Mail'; Owner = 'Messaging'; Availability = 99.71; Incidents = 2; Status = 'Watch' }
///     [pscustomobject]@{ Service = 'File shares'; Owner = 'Infrastructure'; Availability = 99.95; Incidents = 1; Status = 'Healthy' }
///     [pscustomobject]@{ Service = 'VPN'; Owner = 'Network'; Availability = 98.90; Incidents = 4; Status = 'At risk' }
/// )
/// New-OfficePdf -Path .\Reports\Accessible-Review.pdf {
///     Set-OfficePdfCompliance PdfUa1 -Groundwork -Language 'en-US'
///     Set-OfficePdfDocumentProperty -Title 'Service review'
///     PdfHeading 'Service review'
///     PdfTable -InputObject $services
/// }
/// Test-OfficeDocument -Path .\Reports\Accessible-Review.pdf -Check Accessibility, Compliance -Options @{ Profile = 'PdfUa1' }</code>
///   <para>Applies PDF/UA groundwork with a document language, then checks readiness of the saved file.</para>
/// </example>
[Cmdlet(VerbsCommon.Set, "OfficePdfCompliance", DefaultParameterSetName = "Context")]
[OutputType(typeof(void))]
public sealed class SetOfficePdfComplianceCommand : PSCmdlet
{
    /// <summary>Requested generated PDF compliance profile.</summary>
    [Parameter(Mandatory = true, Position = 0, ParameterSetName = "Context")]
    public PdfComplianceProfile Profile { get; set; }

    /// <summary>Configure common PDF/A or PDF/UA groundwork for the selected profile.</summary>
    [Parameter]
    public SwitchParameter Groundwork { get; set; }

    /// <summary>Catalog language used by compliance groundwork.</summary>
    [Parameter]
    public string Language { get; set; } = "en-US";

    /// <inheritdoc />
    protected override void ProcessRecord()
    {

        PdfCommandUtilities.ConfigureOptions(this, options =>
        {
            if (Groundwork.IsPresent) ApplyGroundwork(options);
            else options.RequireCompliance(Profile);
        });
    }

    private void ApplyGroundwork(PdfCreateOptions options)
    {
        switch (Profile)
        {
            case PdfComplianceProfile.PdfUa1:
            case PdfComplianceProfile.PdfUa2:
                options.ConfigurePdfUaGroundwork(Profile, Language);
                break;
            case PdfComplianceProfile.PdfA1B:
            case PdfComplianceProfile.PdfA1A:
            case PdfComplianceProfile.PdfA2B:
            case PdfComplianceProfile.PdfA2U:
            case PdfComplianceProfile.PdfA2A:
            case PdfComplianceProfile.PdfA3B:
            case PdfComplianceProfile.PdfA3U:
            case PdfComplianceProfile.PdfA3A:
            case PdfComplianceProfile.PdfA4:
            case PdfComplianceProfile.PdfA4E:
            case PdfComplianceProfile.PdfA4F:
                options.ConfigurePdfAGroundwork(Profile, Language);
                break;
            default:
                WriteWarning("Groundwork is currently available for PDF/A and PDF/UA profiles.");
                break;
        }
    }
}
