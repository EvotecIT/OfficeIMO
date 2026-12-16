using PSWriteOffice.Foundation;
using System.Management.Automation;
using OfficeIMO.Project;
using PSWriteOffice.Services;

namespace PSWriteOffice.Cmdlets.Project;

/// <summary>Returns project resources.</summary>
/// <example>
///   <summary>Returns project resources.</summary>
///   <code>$project | Get-OfficeProjectResource</code>
/// </example>
/// <example>
///   <summary>Look up resources by UID.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$project = Open-OfficeProject -Path .\Plans\Migration.mpp -ReadOnly
/// Get-OfficeProjectResource -Document $project -Uid 1, 2 | Select-Object Uid, Name</code>
///   <para>Returns only the resources with the given UIDs.</para>
/// </example>
[Cmdlet(VerbsCommon.Get, "OfficeProjectResource", DefaultParameterSetName = "Document")]
[OutputType(typeof(ProjectResource))]
public sealed class GetOfficeProjectResourceCommand : PSCmdlet {
    /// <summary>Project document.</summary>
    [Parameter(ValueFromPipeline = true, ParameterSetName = "Document")]
    public ProjectDocument Document { get; set; } = null!;
    /// <summary>Optional stable identities.</summary>
    [Parameter]
    public int[]? Uid { get; set; }
    /// <inheritdoc />
    protected override void ProcessRecord() {
        Document ??= OfficeDocumentContext.Find<ProjectDocument>() ?? throw new PSInvalidOperationException("Provide -Document or use a Project content block.");
        foreach (var item in Document.Resources) {
            if (Uid != null && !Uid.Contains(item.Uid)) continue;
            WriteObject(item);
        }
    }
}
