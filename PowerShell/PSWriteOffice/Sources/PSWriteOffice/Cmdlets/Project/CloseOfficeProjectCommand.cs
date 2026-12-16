using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.Project;
using PSWriteOffice.Services;

namespace PSWriteOffice.Cmdlets.Project;

/// <summary>Closes a project without implicitly saving it.</summary>
/// <example>
///   <summary>Closes a project without implicitly saving it.</summary>
///   <code>$project | Close-OfficeProject</code>
/// </example>
/// <example>
///   <summary>Read tasks and close.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$project = Open-OfficeProject -Path .\Plans\Office-Move.mpp -ReadOnly
/// Get-OfficeProjectTask -Document $project | Select-Object Uid, Name, Start, Finish
/// Close-OfficeProject -Document $project</code>
///   <para>Lists the tasks of a plan and releases it.</para>
/// </example>
[Cmdlet(VerbsCommon.Close, "OfficeProject", DefaultParameterSetName = "Document")]
[OutputType(typeof(void))]
public sealed class CloseOfficeProjectCommand : PSCmdlet {
    /// <summary>Project to inspect or change.</summary>
    [Parameter(Mandatory = true, ValueFromPipeline = true, ParameterSetName = "Document")]
    public ProjectDocument Document { get; set; } = null!;

    /// <inheritdoc />
    protected override void ProcessRecord() {
        Document.Dispose();
    }
}
