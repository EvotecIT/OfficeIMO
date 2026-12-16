using PSWriteOffice.Foundation;
using System.Management.Automation;
using OfficeIMO.Project;
using PSWriteOffice.Services;

namespace PSWriteOffice.Cmdlets.Project;

/// <summary>Returns project dependencies.</summary>
/// <example>
///   <summary>Returns project dependencies.</summary>
///   <code>$project | Get-OfficeProjectDependency</code>
/// </example>
/// <example>
///   <summary>Count links per dependency type.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$project = Open-OfficeProject -Path .\Plans\Release.mpp -ReadOnly
/// Get-OfficeProjectDependency -Document $project | Group-Object Type | Select-Object Name, Count</code>
///   <para>Summarises how the plan's tasks are linked.</para>
/// </example>
[Cmdlet(VerbsCommon.Get, "OfficeProjectDependency", DefaultParameterSetName = "Document")]
[OutputType(typeof(ProjectDependency))]
public sealed class GetOfficeProjectDependencyCommand : PSCmdlet {
    /// <summary>Project document.</summary>
    [Parameter(ValueFromPipeline = true, ParameterSetName = "Document")]
    public ProjectDocument Document { get; set; } = null!;
    /// <inheritdoc />
    protected override void ProcessRecord() {
        Document ??= OfficeDocumentContext.Find<ProjectDocument>() ?? throw new PSInvalidOperationException("Provide -Document or use a Project content block.");
        foreach (var item in Document.Dependencies) {
            WriteObject(item);
        }
    }
}
