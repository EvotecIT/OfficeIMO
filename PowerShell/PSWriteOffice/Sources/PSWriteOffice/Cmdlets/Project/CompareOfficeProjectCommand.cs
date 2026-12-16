using System.Management.Automation;
using OfficeIMO.Project;

namespace PSWriteOffice.Cmdlets.Project;

/// <summary>Lists what changed between two revisions of a project.</summary>
/// <para>Each result names the changed part, its UID and property, and the values before and after.</para>
/// <example>
///   <summary>List the task changes between two files.</summary>
///   <code>$before = Open-OfficeProject ./plan-monday.mpp -ReadOnly
/// $after = Open-OfficeProject ./plan-friday.mpp -ReadOnly
/// Compare-OfficeProject $before $after | Where-Object Target -eq 'Task' | Format-Table EntityUid, PropertyName, Before, After</code>
/// </example>
/// <example>
///   <summary>List moved tasks between two files.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$before = Open-OfficeProject -Path .\Plans\Monday.mpp -ReadOnly
/// $after = Open-OfficeProject -Path .\Plans\Friday.mpp -ReadOnly
/// Compare-OfficeProject $before $after |
///     Where-Object { $_.Target -eq 'Task' -and $_.PropertyName -eq 'Finish' } |
///     Select-Object EntityUid, Before, After
/// Close-OfficeProject -Document $before
/// Close-OfficeProject -Document $after</code>
///   <para>Shows the tasks whose finish date changed.</para>
/// </example>
[Cmdlet(VerbsData.Compare, "OfficeProject", DefaultParameterSetName = "Document")]
[OutputType(typeof(ProjectChange))]
public sealed class CompareOfficeProjectCommand : PSCmdlet {
    /// <summary>Original project.</summary>
    [Parameter(Mandatory = true, Position = 0, ParameterSetName = "Document")]
    [ValidateNotNull]
    public ProjectDocument ReferenceDocument { get; set; } = null!;

    /// <summary>Changed project.</summary>
    [Parameter(Mandatory = true, Position = 1, ValueFromPipeline = true, ParameterSetName = "Document")]
    [ValidateNotNull]
    public ProjectDocument DifferenceDocument { get; set; } = null!;

    /// <inheritdoc />
    protected override void ProcessRecord() => WriteObject(ReferenceDocument.Compare(DifferenceDocument), true);
}
