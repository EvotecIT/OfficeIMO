using PSWriteOffice.Foundation;
using System.Management.Automation;
using OfficeIMO.Visio;
using PSWriteOffice.Services.Visio;

namespace PSWriteOffice.Cmdlets.Visio;

/// <summary>Loads an existing .vsdx file as an OfficeIMO.Visio document.</summary>
/// <example>
///   <summary>Open and inspect a Visio document.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$diagram = Open-OfficeVisio -Path .\ServiceMap.vsdx
/// (Get-OfficeDocumentInfo -Document $diagram -Detailed).Details.ToText()</code>
///   <para>Loads an existing .vsdx file and creates a deterministic inspection snapshot.</para>
/// </example>
/// <example>
///   <summary>Add a disaster-recovery page.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>Open-OfficeVisio -Path .\Diagrams\Network.vsdx {
///     VisioPage 'DR site' {
///         VisioShape -Key fw -Text 'Firewall' -Left 0.5in -Top 2in
///         VisioShape -Key core -Text 'Core switch' -Left 3.5in -Top 2in
///         VisioShape -Key hosts -Text 'VM hosts' -Left 6.5in -Top 2in
///         VisioConnector -From fw -To core
///         VisioConnector -From core -To hosts
///     }
/// }</code>
///   <para>Adds a new page to an existing diagram and saves it when the block ends.</para>
/// </example>
[Cmdlet(VerbsCommon.Open, "OfficeVisio", DefaultParameterSetName = "Path", SupportsShouldProcess = true)]
[OutputType(typeof(VisioDocument))]
public sealed class OpenOfficeVisioCommand : OfficeLifecycleCmdlet<VisioDocument>
{
    /// <summary>An optional authoring block; omission returns the live document.</summary>
    [Parameter(ParameterSetName = "Path", Position = 1)]
    [Parameter(ParameterSetName = "LiteralPath", Position = 1)]
    [ValidateNotNull]
    public override ScriptBlock? Content { get => base.Content; set => base.Content = value; }

    /// <summary>Emit the FileInfo after a completed authoring block.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "LiteralPath")]
    public override SwitchParameter PassThru { get => base.PassThru; set => base.PassThru = value; }

    /// <summary>Open the saved document after a completed authoring block.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "LiteralPath")]
    public override SwitchParameter Show { get => base.Show; set => base.Show = value; }

    /// <summary>Visio .vsdx path.</summary>
    [Parameter(Mandatory = true, Position = 0, ValueFromPipeline = true, ParameterSetName = "Path")]
    public string Path { get; set; } = string.Empty;
    /// <summary>Exact source path without wildcard expansion.</summary>
    [Parameter(Mandatory = true, ValueFromPipelineByPropertyName = true, ParameterSetName = "LiteralPath")]
    [Alias("PSPath", "FullName")]
    public string LiteralPath { get; set; } = string.Empty;

    /// <summary>Native load options or a hashtable of their properties, such as MaxInputBytes and Limits.</summary>
    [Parameter, OfficeOptionsTransformation(typeof(VisioLoadOptions)), ValidateNotNull]
    public VisioLoadOptions? LoadOptions { get; set; }

    /// <summary>Loads with the engine's limits for files from outside. Use -LoadOptions instead to set the limits yourself.</summary>
    [Parameter]
    public SwitchParameter Untrusted { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        if (Untrusted.IsPresent && LoadOptions != null)
            throw new PSArgumentException("Use either -Untrusted or -LoadOptions.", nameof(Untrusted));
        VisioLoadOptions? options = Untrusted.IsPresent ? VisioLoadOptions.UntrustedDefaults : LoadOptions;
        foreach (var path in OfficePath.ResolveInput(SessionState, ParameterSetName == "LiteralPath" ? LiteralPath : Path, ParameterSetName == "LiteralPath"))
            RunDocument(path, false, false, source => VisioDocument.Load(source!, options), (document, destination, allowLoss) => document.Save(destination, new VisioSaveOptions { LossPolicy = allowLoss ? OfficeLossPolicy.Report : OfficeLossPolicy.Fail }));
    }
    /// <inheritdoc />
    protected override void InvokeContent(VisioDocument document) {
        using var context = VisioDslContext.Enter(document);
        using (context.Push(document.Pages[0])) Content!.InvokeReturnAsIs();
    }
}
