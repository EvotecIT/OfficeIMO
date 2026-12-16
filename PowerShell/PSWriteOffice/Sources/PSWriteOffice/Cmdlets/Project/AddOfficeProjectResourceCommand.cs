using PSWriteOffice.Foundation;
using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.Project;
using PSWriteOffice.Services;

namespace PSWriteOffice.Cmdlets.Project;

/// <summary>Adds a work resource with an optional standard rate.</summary>
/// <example>
///   <summary>Adds a work resource with an optional standard rate.</summary>
///   <code>$project | Add-OfficeProjectResource -Name Engineer -StandardRate 125 -PassThru</code>
/// </example>
/// <example>
///   <summary>Add the team with rates.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$team = Import-OfficeCsv -Path .\Data\Team.csv
/// New-OfficeProject -Path .\Plans\Migration.mpp -Name 'Mail migration' {
///     foreach ($member in $team) {
///         Add-OfficeProjectResource $member.Name -StandardRate ([decimal]$member.HourlyRate)
///     }
/// }</code>
///   <para>Adds one resource per team member with an hourly standard rate from a CSV.</para>
/// </example>
[Cmdlet(VerbsCommon.Add, "OfficeProjectResource", DefaultParameterSetName = "Document")]
[OutputType(typeof(ProjectResource))]
[Alias("ProjectResource") ]
public sealed class AddOfficeProjectResourceCommand : PSCmdlet {
    /// <summary>Project to inspect or change.</summary>
    [Parameter(ValueFromPipeline = true, ParameterSetName = "Document")]
    public ProjectDocument Document { get; set; } = null!;

    /// <summary>Resource name.</summary>
    [Parameter(Mandatory = true, Position = 0)]
    public string Name { get; set; } = string.Empty;

    /// <summary>Standard work rate in the project currency.</summary>
    [Parameter]
    [ValidateRange(0d, double.MaxValue)]
    public decimal? StandardRate { get; set; }

    /// <summary>Return the created or changed object.</summary>
    [Parameter]
    public SwitchParameter PassThru { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        Document ??= OfficeDocumentContext.Find<ProjectDocument>() ?? throw new PSInvalidOperationException("Provide -Document or use a Project content block.");
        var resource = Document.Resources.AddWork(Name);
        resource.StandardRate = StandardRate;
        resource.IsNull = false;
        Document.NormalizeDisplayIds(overwriteExplicit: false);
        if (PassThru.IsPresent) WriteObject(resource);
    }
}
