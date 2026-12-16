using System.Management.Automation;
using OfficeIMO.ChartForgeX;
using PSWriteOffice.Services.Visuals;
using OfficeIMO.Visio.ChartForgeX;

namespace PSWriteOffice.Cmdlets.Visio;

/// <summary>Converts CFX semantic visual-artifact input into a native editable OfficeIMO.Visio document.</summary>
/// <example>
///   <summary>Convert an ImagePlayground topology into editable Visio objects.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$visio = $topology | ConvertTo-ImageVisualArtifact | ConvertTo-OfficeVisioVisual
/// $visio.Document | Save-OfficeVisio -Path .\Topology.vsdx</code>
///   <para>Consumes the portable CFX semantic payload and returns the document, page, and fidelity report.</para>
/// </example>
/// <example>
///   <summary>Edit a converted topology before saving.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$visual = Get-Content -Path .\Topology.cfx.json -Raw | ConvertTo-OfficeVisioVisual -PageName 'Topology' -UseNaturalPageSize
/// $visual.Report
/// Add-OfficeVisioPage -Document $visual.Document -Name 'Notes' {
///     VisioTextBox 'Generated from the monitoring export on 26 October 2026' -Left 1in -Top 0.5in -Width 6in
/// }
/// Save-OfficeVisio -Document $visual.Document -Path .\Diagrams\Topology.vsdx</code>
///   <para>Converts the artifact, adds a note page and saves the result as .vsdx.</para>
/// </example>
[Cmdlet(VerbsData.ConvertTo, "OfficeVisioVisual", DefaultParameterSetName = "InputObject")]
[OutputType(typeof(OfficeVisioVisualConversionResult))]
public sealed class ConvertToOfficeVisioVisualCommand : OfficeVisioVisualCommandBase
{
    /// <summary>Typed CFX artifact, semantic envelope/JSON, ImagePlayground portable artifact, or prior conversion result.</summary>
    [Parameter(Mandatory = true, ValueFromPipeline = true, Position = 0, ParameterSetName = "InputObject")]
    public object InputObject { get; set; } = null!;

    /// <inheritdoc />
    protected override void ProcessRecord()
    {
        if (BufferPipelineByte(InputObject))
        {
            return;
        }

        WriteObject(ResolveVisioVisual(InputObject));
    }

    /// <inheritdoc />
    protected override void EndProcessing()
    {
        byte[]? jsonBytes = CompletePipelineBytes();
        if (jsonBytes != null)
        {
            WriteObject(ResolveVisioVisual(jsonBytes));
        }
    }
}
