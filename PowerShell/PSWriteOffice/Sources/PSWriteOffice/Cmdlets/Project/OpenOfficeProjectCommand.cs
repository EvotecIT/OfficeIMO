using PSWriteOffice.Foundation;
using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.Project;
using PSWriteOffice.Services;

namespace PSWriteOffice.Cmdlets.Project;

/// <summary>Loads a project without calculating or executing its content.</summary>
/// <example>
///   <summary>Loads a project without calculating or executing its content.</summary>
///   <code>Open-OfficeProject -Path ./delivery.mpp -ReadOnly</code>
/// </example>
/// <example>
///   <summary>Add a task to an existing plan.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>Open-OfficeProject -Path .\Plans\Office-Move.mpp {
///     Add-OfficeProjectTask 'Post-move review' -DurationDays 1
/// }</code>
///   <para>Adds a review task and saves the project when the block ends.</para>
/// </example>
[Cmdlet(VerbsCommon.Open, "OfficeProject", DefaultParameterSetName = "Path", SupportsShouldProcess = true)]
[OutputType(typeof(ProjectDocument))]
public sealed class OpenOfficeProjectCommand : OfficeLifecycleCmdlet<ProjectDocument> {
    /// <summary>An optional authoring block; omission returns the live document.</summary>
    [Parameter(ParameterSetName = "Path", Position = 1)]
    [Parameter(ParameterSetName = "LiteralPath", Position = 1)]
    [ValidateNotNull]
    public override ScriptBlock? Content { get => base.Content; set => base.Content = value; }

    /// <summary>Emit the FileInfo after a completed authoring block.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "LiteralPath")]
    public override SwitchParameter PassThru { get => base.PassThru; set => base.PassThru = value; }

    /// <summary>Explicitly accept native-save loss for an authoring block.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "LiteralPath")]
    public override SwitchParameter AllowLoss { get => base.AllowLoss; set => base.AllowLoss = value; }

    /// <summary>Literal filesystem path.</summary>
    [Parameter(Mandatory = true, Position = 0, ValueFromPipeline = true, ParameterSetName = "Path")]
    public string Path { get; set; } = string.Empty;
    /// <summary>Exact source path without wildcard expansion.</summary>
    [Parameter(Mandatory = true, ValueFromPipelineByPropertyName = true, ParameterSetName = "LiteralPath")]
    [Alias("PSPath", "FullName")]
    public string LiteralPath { get; set; } = string.Empty;


    /// <summary>Open without allowing edits.</summary>
    [Parameter]
    public SwitchParameter ReadOnly { get; set; }

    /// <summary>Native load options or a hashtable of their properties, such as MaxInputBytes and MaxTasks.</summary>
    [Parameter, OfficeOptionsTransformation(typeof(ProjectLoadOptions)), ValidateNotNull]
    public ProjectLoadOptions? LoadOptions { get; set; }

    /// <summary>Loads with the engine's limits for files from outside. These open read-only. Use -LoadOptions instead to set the limits yourself.</summary>
    [Parameter]
    public SwitchParameter Untrusted { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        if (Untrusted.IsPresent && LoadOptions != null) throw new PSArgumentException("Use either -Untrusted or -LoadOptions.");
        foreach (var path in OfficePath.ResolveInput(SessionState, ParameterSetName == "LiteralPath" ? LiteralPath : Path, ParameterSetName == "LiteralPath"))
            RunDocument(path, false, false, source => ProjectDocument.Load(source!, BuildLoadOptions()), (document, destination, allowLoss) => document.Save(destination, new ProjectSaveOptions { LossPolicy = allowLoss ? OfficeLossPolicy.Report : OfficeLossPolicy.Fail }));
    }
    private ProjectLoadOptions BuildLoadOptions() {
        ProjectLoadOptions options = Untrusted.IsPresent ? ProjectLoadOptions.UntrustedDefaults : LoadOptions?.Clone() ?? new ProjectLoadOptions();
        if (ReadOnly.IsPresent) options.AccessMode = DocumentAccessMode.ReadOnly;
        options.PersistenceMode = DocumentPersistenceMode.Explicit;
        return options;
    }

    /// <inheritdoc />
    protected override void InvokeContent(ProjectDocument document) {
        using (OfficeDocumentContext.Push(document)) Content!.InvokeReturnAsIs();
    }
}
