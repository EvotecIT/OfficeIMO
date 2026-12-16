using System.Management.Automation;
using OfficeIMO.Markdown;
using PSWriteOffice.Foundation;
using PSWriteOffice.Services.Markdown;

namespace PSWriteOffice.Cmdlets.Markdown;

/// <summary>Opens native Markdown from a file or parses text; a file content block saves atomically.</summary>
/// <example><summary>Open a literal path from a file pipeline.</summary>
/// <code>$document = Get-Item -LiteralPath './Review[final].md' | Open-OfficeMarkdown</code></example>
/// <example><summary>Parse text with bounded reader options.</summary>
/// <code>Open-OfficeMarkdown -Text '# Report' -LoadOptions (New-OfficeMarkdownLoadOptions -MaxInputCharacters 500000)</code></example>
[Cmdlet(VerbsCommon.Open, "OfficeMarkdown", DefaultParameterSetName = "Path", SupportsShouldProcess = true)]
[OutputType(typeof(MarkdownDocument), typeof(FileInfo))]
public sealed class OpenOfficeMarkdownCommand : OfficeLifecycleCmdlet<MarkdownDocument> {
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

    /// <summary>Open the saved document after a completed authoring block.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "LiteralPath")]
    public override SwitchParameter Show { get => base.Show; set => base.Show = value; }

    /// <summary>Markdown source with FileSystem wildcard expansion.</summary>
    [Parameter(Mandatory = true, Position = 0, ValueFromPipeline = true, ParameterSetName = "Path")]
    [SupportsWildcards, ValidateNotNullOrEmpty]
    public string Path { get; set; } = string.Empty;
    /// <summary>Literal source path, including FileInfo.FullName and provider PSPath.</summary>
    [Parameter(Mandatory = true, ValueFromPipelineByPropertyName = true, ParameterSetName = "LiteralPath")]
    [Alias("FullName", "PSPath"), ValidateNotNullOrEmpty]
    public string LiteralPath { get; set; } = string.Empty;
    /// <summary>Markdown to parse without a file or authoring block.</summary>
    [Parameter(Mandatory = true, ParameterSetName = "Text"), AllowEmptyString]
    public string Text { get; set; } = string.Empty;
    /// <summary>Load options, or a hashtable of their properties.</summary>
    [Parameter, OfficeOptionsTransformation(typeof(MarkdownLoadOptions)), ValidateNotNull]
    public MarkdownLoadOptions? LoadOptions { get; set; }
    /// <summary>Use the engine's untrusted limits, for files from outside. Use -LoadOptions instead to set the limits yourself.</summary>
    [Parameter]
    public SwitchParameter Untrusted { get; set; }
    /// <summary>Native settings used when saving a file content block.</summary>
    [Parameter(ParameterSetName = "Path"), Parameter(ParameterSetName = "LiteralPath")]
    [OfficeOptionsTransformation(typeof(MarkdownSaveOptions)), ValidateNotNull]
    public MarkdownSaveOptions? SaveOptions { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        if (Untrusted.IsPresent && LoadOptions != null) {
            InvalidArgument(new PSArgumentException("Use either -Untrusted or -LoadOptions."), LoadOptions);
            return;
        }
        MarkdownLoadOptions? reader = Untrusted.IsPresent ? MarkdownLoadOptions.UntrustedDefaults : LoadOptions;
        if (ParameterSetName == "Text") {
            if (Content != null || MyInvocation.BoundParameters.ContainsKey(nameof(PassThru)) ||
                MyInvocation.BoundParameters.ContainsKey(nameof(Show)) || MyInvocation.BoundParameters.ContainsKey(nameof(AllowLoss))) {
                InvalidArgument(new PSArgumentException("Text only parses a document; content blocks and save controls require a file path."), Text);
                return;
            }
            WriteObject(MarkdownDocument.Parse(Text, reader));
            return;
        }
        if (Content == null && (SaveOptions != null || MyInvocation.BoundParameters.ContainsKey(nameof(AllowLoss)))) {
            InvalidArgument(new PSArgumentException("Save settings require a content block; use Save-OfficeMarkdown for a live document."), Path);
            return;
        }
        MarkdownSaveOptions writer = SaveOptions?.Clone() ?? new MarkdownSaveOptions();
        if (MyInvocation.BoundParameters.ContainsKey(nameof(AllowLoss))) writer.LossPolicy = AllowLoss.IsPresent ? OfficeLossPolicy.Report : OfficeLossPolicy.Fail;
        bool literal = ParameterSetName == "LiteralPath";
        foreach (string source in OfficePath.ResolveInput(SessionState, literal ? LiteralPath : Path, literal)) {
            RunDocument(source, isNew: false, force: false, path => MarkdownDocument.Load(path!, reader),
                (document, path, _) => document.Save(path, writer), saveOptions: writer);
        }
    }
    /// <inheritdoc />
    protected override void InvokeContent(MarkdownDocument document) {
        using (MarkdownDslContext.Enter(document)) Content!.Invoke();
    }
}
