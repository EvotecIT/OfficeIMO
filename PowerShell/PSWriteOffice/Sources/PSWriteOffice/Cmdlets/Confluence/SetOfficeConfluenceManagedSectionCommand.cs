using System.Management.Automation;
using OfficeIMO.Confluence;
using PSWriteOffice.Models.Confluence;

namespace PSWriteOffice.Cmdlets.Confluence;

/// <summary>Safely replaces one marker-delimited section in a Confluence storage body.</summary>
/// <example>
/// <summary>Replace a generated report while preserving owner-authored content.</summary>
/// <code>$result = Set-OfficeConfluenceManagedSection -ExistingBody $storage -SectionId daily-report -Replacement $html -AppendIfMissing</code>
/// <para>Returns before/after hashes and the updated body without contacting Confluence.</para>
/// </example>
/// <example>
///   <summary>Refresh one section of a hand-written page.</summary>
///   <code>$page = Get-OfficeConfluencePage -Session $session -PageId 12345 -BodyFormat Storage
/// $table = Get-Service | Where-Object Status -eq 'Stopped' | Select-Object Name, DisplayName | ConvertTo-Html -Fragment
/// $section = Set-OfficeConfluenceManagedSection -ExistingBody $page.Body.Storage.Value -SectionId stopped-services -Replacement ($table -join '') -AppendIfMissing
/// $update = @{
///     Session = $session
///     PageId = $page.Id
///     Title = $page.Title
///     Content = $section.UpdatedBody
///     ContentFormat = 'Storage'
/// }
/// Publish-OfficeConfluencePage @update</code>
///   <para>Updates only the generated part of a page and leaves the rest of the authors' text intact.</para>
/// </example>
[Cmdlet(VerbsCommon.Set, "OfficeConfluenceManagedSection", DefaultParameterSetName = "ExistingBody")]
[OutputType(typeof(ConfluenceManagedSectionResult), typeof(string))]
public sealed class SetOfficeConfluenceManagedSectionCommand : PSCmdlet
{
    /// <summary>Existing Confluence storage body.</summary>
    [Parameter(Mandatory = true, ValueFromPipeline = true, ParameterSetName = "ExistingBody")]
    [AllowEmptyString]
    public string ExistingBody { get; set; } = string.Empty;

    /// <summary>Stable marker identifier.</summary>
    [Parameter(Mandatory = true)]
    [ValidateNotNullOrEmpty]
    public string SectionId { get; set; } = string.Empty;

    /// <summary>Replacement storage-format content.</summary>
    [Parameter(Mandatory = true)]
    [AllowEmptyString]
    public string Replacement { get; set; } = string.Empty;

    /// <summary>Append a new marker pair when the section does not exist.</summary>
    [Parameter]
    public SwitchParameter AppendIfMissing { get; set; }

    /// <summary>Result returns the section result with hashes; Body returns only the updated body string.</summary>
    [Parameter]
    public OfficeConfluenceManagedSectionOutput As { get; set; } = OfficeConfluenceManagedSectionOutput.Result;

    /// <inheritdoc />
    protected override void ProcessRecord()
    {
        var result = ConfluenceManagedSection.Apply(
            ExistingBody,
            SectionId,
            Replacement,
            AppendIfMissing.IsPresent ? ConfluenceMissingSectionBehavior.Append : ConfluenceMissingSectionBehavior.Fail);
        WriteObject(As == OfficeConfluenceManagedSectionOutput.Body ? result.UpdatedBody : result);
    }
}
